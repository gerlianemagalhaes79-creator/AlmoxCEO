import React, { useMemo, useState, useEffect } from 'react';
import {
  ShoppingCart,
  AlertTriangle,
  ClipboardList,
  EyeOff,
  RotateCcw,
  Download,
  FileSpreadsheet,
  Save,
  TrendingUp,
  TrendingDown,
  Minus,
  Check,
  X,
  Calendar,
  ChevronDown,
  ChevronUp,
  PackageCheck,
  Trash2,
  Eye,
  DollarSign,
  Info,
  Clock
} from 'lucide-react';
import {
  format,
  subDays,
  startOfDay,
  endOfDay,
  endOfMonth,
  differenceInCalendarDays,
  parseISO,
  isValid as isValidDate
} from 'date-fns';
import * as XLSX from 'xlsx';
import { jsPDF } from 'jspdf';
import autoTable from 'jspdf-autotable';
import {
  Item,
  Transaction,
  MaterialRequest,
  RequestItem,
  PurchasePlan,
  PurchasePlanItem,
  PurchasePlanStatus,
  PurchaseHiddenItem,
  PurchaseSafetyMargin,
  PurchaseUrgency,
  PurchaseTrend,
  PurchaseAbcClass
} from '../types';

export interface ExpiringBatchRisk {
  itemId: string;
  materialKey: string;
  materialName: string;
  category: string;
  supplier: string;
  batchNumber: string;
  expiryDate: string;
  daysToExpiry: number;
  batchQuantity: number;
  atRiskQty: number;
  unitPrice: number;
  atRiskValue: number;
  unitMeasure: string;
  reason: string;
}

export interface MaterialPlanningRow {
  materialKey: string;
  code: string;
  name: string;
  category: string;
  supplier: string;
  unitMeasure: string;
  validStock: number;
  expiredStock: number;
  inTransitQty: number;
  totalWindowConsumption: number;
  dailyConsumption: number;
  monthlyConsumption: number;
  firstHalfConsumption: number;
  secondHalfConsumption: number;
  trend: PurchaseTrend;
  trendPct: number | null;
  periodDemand: number;
  safetyStock: number;
  totalNeed: number;
  suggestedQty: number;
  coverageDays: number | null;
  lastNonZeroPrice: number;
  urgency: PurchaseUrgency;
  abcClass: PurchaseAbcClass;
  annualizedValue: number;
  repressedDemand: number;
  repressedRequestsCount: number;
  expiringBatchesAtRisk: ExpiringBatchRisk[];
  totalExpiryRiskValue: number;
}

interface PurchasePlanningProps {
  items: Item[];
  transactions: Transaction[];
  requests: MaterialRequest[];
  allRequestItems: RequestItem[];
  savedPlans: PurchasePlan[];
  hiddenItems: PurchaseHiddenItem[];
  isAlmoxarifado: boolean;
  isDirector: boolean;
  letterheadImage: string | null;
  categories: string[];
  onSavePlan: (plan: Omit<PurchasePlan, 'id' | 'createdAt' | 'updatedAt' | 'createdBy' | 'createdByName'>) => Promise<void>;
  onUpdatePlanStatus: (planId: string, status: PurchasePlanStatus) => Promise<void>;
  onUpdatePlanItemsReceipt: (planId: string, items: PurchasePlanItem[], nextStatus?: PurchasePlanStatus) => Promise<void>;
  onDeletePlan: (planId: string) => Promise<void>;
  onHideMaterial: (material: { materialKey: string; name: string; category: string; reason?: string }) => Promise<void>;
  onRestoreMaterial: (hiddenId: string) => Promise<void>;
  showToast: (message: string, type?: 'success' | 'error' | 'info') => void;
}

const MONTH_NAMES = [
  'Janeiro', 'Fevereiro', 'Março', 'Abril', 'Maio', 'Junho',
  'Julho', 'Agosto', 'Setembro', 'Outubro', 'Novembro', 'Dezembro'
];

const PLAN_STATUS_OPTIONS: PurchasePlanStatus[] = [
  'Rascunho',
  'Enviado para Compras',
  'Aprovado/Empenhado',
  'Concluído',
  'Cancelado'
];

const normalizeText = (str: string | null | undefined): string =>
  (str || '').normalize('NFD').replace(/[\u0300-\u036f]/g, '').trim().toLowerCase();

const parseSafeDate = (raw: string | null | undefined): Date | null => {
  if (!raw || raw === 'Indeterminada' || raw === '---') return null;
  const trimmed = raw.trim();
  if (/^\d{4}-\d{2}-\d{2}/.test(trimmed)) {
    const parsed = parseISO(trimmed.slice(0, 10));
    return isValidDate(parsed) ? parsed : null;
  }
  const d = new Date(trimmed);
  return isValidDate(d) ? d : null;
};

const isRealConsumptionExit = (t: Transaction): boolean => {
  if (t.deletedAt || t.type !== 'exit' || t.isReturn) return false;
  const excludedReasons = new Set(['doacao', 'vencido', 'perda', 'troca', 'permuta', 'ajuste', 'devolucao']);
  if (t.exitReason && excludedReasons.has(t.exitReason)) return false;

  const combinedMeta = normalizeText(`${t.sector || ''} ${t.observation || ''} ${t.responsible || ''} ${t.expiryReason || ''}`);
  const forbiddenKeywords = [
    'devoluc', 'doac', 'troca', 'permuta', 'vencid',
    'descarte', 'perda', 'avaria', 'ajuste', 'balanc', 'inventar'
  ];
  if (forbiddenKeywords.some(kw => combinedMeta.includes(kw))) {
    return false;
  }

  return t.exitReason === 'consumo' || !t.exitReason;
};

const formatCurrency = (val: number): string =>
  val.toLocaleString('pt-BR', { style: 'currency', currency: 'BRL' });

const formatNumber = (val: number, decimals = 0): string =>
  val.toLocaleString('pt-BR', { minimumFractionDigits: decimals, maximumFractionDigits: decimals });

export const PurchasePlanning: React.FC<PurchasePlanningProps> = ({
  items,
  transactions,
  requests,
  allRequestItems,
  savedPlans,
  hiddenItems,
  isAlmoxarifado,
  isDirector,
  letterheadImage,
  categories,
  onSavePlan,
  onUpdatePlanStatus,
  onUpdatePlanItemsReceipt,
  onDeletePlan,
  onHideMaterial,
  onRestoreMaterial,
  showToast
}) => {
  const canEdit = isAlmoxarifado && !isDirector;

  // Sub-tabs
  const [subTab, setSubTab] = useState<'analysis' | 'risks' | 'plans' | 'hidden'>('analysis');

  // Configurable header parameters
  const today = useMemo(() => new Date(), []);
  const defaultHorizon = useMemo(() => {
    const d = new Date(today.getFullYear(), today.getMonth() + 3, 1);
    return `${d.getFullYear()}-${String(d.getMonth() + 1).padStart(2, '0')}`;
  }, [today]);

  const [horizonMonth, setHorizonMonth] = useState<string>(defaultHorizon);
  const [windowDays, setWindowDays] = useState<90 | 180 | 365>(90);
  const [safetyMargin, setSafetyMargin] = useState<PurchaseSafetyMargin>('20%');
  const locationFilter: 'Almoxarifado' | 'Farmácia' | 'Todos' = 'Almoxarifado';
  const [categoryFilter, setCategoryFilter] = useState('all');

  // Interactive table overrides & selection
  const [deselectedKeys, setDeselectedKeys] = useState<Set<string>>(new Set());
  const [manualSelectedKeys, setManualSelectedKeys] = useState<Set<string>>(new Set());
  const [customQuantities, setCustomQuantities] = useState<Record<string, number>>({});
  const [itemObservations, setItemObservations] = useState<Record<string, string>>({});
  const [editingObsKey, setEditingObsKey] = useState<string | null>(null);

  // Modals
  const [showSaveModal, setShowSaveModal] = useState(false);
  const [planTitle, setPlanTitle] = useState('');
  const [planProtocol, setPlanProtocol] = useState('');
  const [planStatus, setPlanStatus] = useState<PurchasePlanStatus>('Rascunho');
  const [planObservations, setPlanObservations] = useState('');
  const [isSavingPlan, setIsSavingPlan] = useState(false);

  const [hideModalTarget, setHideModalTarget] = useState<{ materialKey: string; name: string; category: string } | null>(null);
  const [hideReason, setHideReason] = useState('Descontinuado / Compra eventual');

  const [expandedPlanId, setExpandedPlanId] = useState<string | null>(null);
  const [planReceiptDrafts, setPlanReceiptDrafts] = useState<Record<string, Record<string, number>>>({});
  const [confirmDeletePlanId, setConfirmDeletePlanId] = useState<string | null>(null);

  // Horizon days calculation (calendar days from today until the end of chosen month)
  const { horizonEndDate, horizonDays, horizonLabel } = useMemo(() => {
    const [yStr, mStr] = horizonMonth.split('-');
    const year = Number(yStr) || today.getFullYear();
    const monthIdx = (Number(mStr) || (today.getMonth() + 1)) - 1;
    const targetMonthStart = new Date(year, monthIdx, 1);
    const targetEnd = endOfMonth(targetMonthStart);
    const days = Math.max(1, differenceInCalendarDays(startOfDay(targetEnd), startOfDay(today)) + 1);
    return {
      horizonEndDate: targetEnd,
      horizonDays: days,
      horizonLabel: `${MONTH_NAMES[monthIdx] || ''}/${year}`
    };
  }, [horizonMonth, today]);

  const [selYear, selMonth] = useMemo(() => {
    const [y, m] = horizonMonth.split('-').map(Number);
    return [y || today.getFullYear(), m || (today.getMonth() + 1)];
  }, [horizonMonth, today]);

  const hiddenKeysSet = useMemo(() => new Set(hiddenItems.map(h => h.materialKey)), [hiddenItems]);

  // Calculate active units in transit from saved plans (Enviado para Compras / Aprovado/Empenhado)
  const inTransitByMaterial = useMemo(() => {
    const map: Record<string, number> = {};
    savedPlans.forEach(plan => {
      if (plan.status === 'Enviado para Compras' || plan.status === 'Aprovado/Empenhado') {
        plan.items.forEach(pi => {
          const remaining = Math.max(0, (Number(pi.plannedQty) || 0) - (Number(pi.receivedQty) || 0));
          if (remaining > 0) {
            map[pi.materialKey] = (map[pi.materialKey] || 0) + remaining;
          }
        });
      }
    });
    return map;
  }, [savedPlans]);

  // Core Planning Calculation Engine
  const { planningRows, allExpiringRisks } = useMemo(() => {
    const todayStart = startOfDay(today);
    const todayEnd = endOfDay(today);
    const windowStart = startOfDay(subDays(today, windowDays));
    const midpointMs = windowStart.getTime() + (todayEnd.getTime() - windowStart.getTime()) / 2;

    const activeItems = items.filter(i => {
      if (i.deletedAt) return false;
      if ((i.location || 'Almoxarifado') !== locationFilter) return false;
      return true;
    });

    interface MaterialBucket {
      materialKey: string;
      code: string;
      name: string;
      category: string;
      supplier: string;
      unitMeasure: string;
      batches: Item[];
      validBatches: { batch: Item; expiryDate: Date | null }[];
      validStock: number;
      expiredStock: number;
      lastNonZeroPrice: number;
      firstHalfConsumption: number;
      secondHalfConsumption: number;
      totalWindowConsumption: number;
      repressedDemand: number;
      repressedRequestsSet: Set<string>;
    }

    const materialMap = new Map<string, MaterialBucket>();
    const itemIdToKey = new Map<string, string>();
    const nameToKey = new Map<string, string>();

    const getOrCreateBucket = (rawName: string, rawCode?: string): MaterialBucket => {
      const codeTrim = (rawCode || '').trim();
      const normName = normalizeText(rawName);
      const key = codeTrim ? `code:${normalizeText(codeTrim)}` : (nameToKey.get(normName) || normName);
      if (!materialMap.has(key)) {
        materialMap.set(key, {
          materialKey: key,
          code: codeTrim,
          name: rawName.trim(),
          category: 'Outros',
          supplier: 'Não informado',
          unitMeasure: 'Unidade (UN)',
          batches: [],
          validBatches: [],
          validStock: 0,
          expiredStock: 0,
          lastNonZeroPrice: 0,
          firstHalfConsumption: 0,
          secondHalfConsumption: 0,
          totalWindowConsumption: 0,
          repressedDemand: 0,
          repressedRequestsSet: new Set()
        });
      }
      if (normName && !nameToKey.has(normName)) {
        nameToKey.set(normName, key);
      }
      return materialMap.get(key)!;
    };

    // 1. Group active inventory batches
    activeItems.forEach(item => {
      const rawCode = ((item as unknown as { code?: string }).code || '').trim();
      const bucket = getOrCreateBucket(item.name, rawCode);
      if (item.id) itemIdToKey.set(item.id, bucket.materialKey);
      bucket.batches.push(item);

      if (item.category && bucket.category === 'Outros') bucket.category = item.category;
      if (item.supplier && bucket.supplier === 'Não informado') bucket.supplier = item.supplier;
      if (item.unit_measure?.trim()) bucket.unitMeasure = item.unit_measure.trim();
      if (!bucket.code && rawCode) bucket.code = rawCode;

      const qty = Number(item.quantity) || 0;
      const expDate = parseSafeDate(item.expiry_date);
      if (expDate && startOfDay(expDate) < todayStart) {
        bucket.expiredStock += qty;
      } else {
        bucket.validStock += qty;
        if (qty > 0) {
          bucket.validBatches.push({ batch: item, expiryDate: expDate });
        }
      }
    });

    // Determine latest non-zero price per material
    materialMap.forEach(bucket => {
      const sortedByRecency = [...bucket.batches].sort((a, b) => {
        const da = new Date((a as unknown as { createdAt?: string; date?: string }).createdAt || (a as unknown as { date?: string }).date || 0).getTime();
        const db = new Date((b as unknown as { createdAt?: string; date?: string }).createdAt || (b as unknown as { date?: string }).date || 0).getTime();
        return db - da;
      });
      const withPrice = sortedByRecency.find(b => (Number(b.unit_price) || 0) > 0);
      bucket.lastNonZeroPrice = withPrice ? Number(withPrice.unit_price) : 0;

      // Prefer category/supplier/unit from most recent batch when available
      if (sortedByRecency.length > 0) {
        const newestWithCat = sortedByRecency.find(b => b.category);
        const newestWithSup = sortedByRecency.find(b => b.supplier);
        const newestWithUnit = sortedByRecency.find(b => b.unit_measure?.trim());
        if (newestWithCat?.category) bucket.category = newestWithCat.category;
        if (newestWithSup?.supplier) bucket.supplier = newestWithSup.supplier;
        if (newestWithUnit?.unit_measure?.trim()) bucket.unitMeasure = newestWithUnit.unit_measure.trim();
      }
    });

    // 2. Real Consumption from Transactions within historical window
    transactions.forEach(t => {
      if ((t.location || 'Almoxarifado') !== locationFilter) return;
      if (!isRealConsumptionExit(t)) return;
      const tDate = parseSafeDate(t.date) || new Date(t.date);
      if (!isValidDate(tDate)) return;
      const tMs = tDate.getTime();
      if (tMs < windowStart.getTime() || tMs > todayEnd.getTime()) return;

      const resolvedKey = itemIdToKey.get(t.item_id) || nameToKey.get(normalizeText(t.item_name));
      let bucket: MaterialBucket | undefined;
      if (resolvedKey && materialMap.has(resolvedKey)) {
        bucket = materialMap.get(resolvedKey);
      } else {
        // Also check deleted items if transaction occurred in window and material wasn't active
        const anyItem = items.find(i => i.id === t.item_id || normalizeText(i.name) === normalizeText(t.item_name));
        if (anyItem && !anyItem.deletedAt) {
          bucket = getOrCreateBucket(t.item_name);
        } else if (!anyItem) {
          bucket = getOrCreateBucket(t.item_name);
        }
      }
      if (!bucket) return;

      const qty = Number(t.quantity) || 0;
      if (qty <= 0) return;

      bucket.totalWindowConsumption += qty;
      if (tMs < midpointMs) {
        bucket.firstHalfConsumption += qty;
      } else {
        bucket.secondHalfConsumption += qty;
      }
      if (t.supplier && bucket.supplier === 'Não informado') {
        bucket.supplier = t.supplier;
      }
    });

    // 3. Repressed Demand from Sector Requests within historical window
    const validRequestsMap = new Map<string, MaterialRequest>();
    requests.forEach(r => {
      if (r.deletedAt || r.isReturn) return;
      const rDate = parseSafeDate(r.date) || new Date(r.date);
      if (!isValidDate(rDate)) return;
      if (rDate.getTime() >= windowStart.getTime() && rDate.getTime() <= todayEnd.getTime()) {
        validRequestsMap.set(r.id, r);
      }
    });

    allRequestItems.forEach(ri => {
      const parentReq = validRequestsMap.get(ri.request_id);
      if (!parentReq) return;

      const normProd = normalizeText(ri.product_name);
      const key = itemIdToKey.get(ri.product_id) || nameToKey.get(normProd);
      const bucket = key ? materialMap.get(key) : undefined;
      if (!bucket) return;

      const reqQty = Number(ri.quantity_requested) || 0;
      const appQty = Number(ri.quantity_approved) || 0;
      let deficit = 0;

      if (
        parentReq.status === 'PENDENTE' ||
        parentReq.status === 'APROVADO' ||
        parentReq.status === 'SEPARADO' ||
        parentReq.status === 'EM_SEPARACAO' ||
        parentReq.status === 'RECUSADO'
      ) {
        deficit = Math.max(0, reqQty);
      } else if (parentReq.status === 'ENTREGUE') {
        deficit = Math.max(0, reqQty - appQty);
      }

      if (deficit > 0) {
        bucket.repressedDemand += deficit;
        bucket.repressedRequestsSet.add(parentReq.id);
      }
    });

    // 4. Compute Metrics + FEFO Expiry Simulation + Urgency
    const rowsBeforeAbc: MaterialPlanningRow[] = [];
    const collectedRisks: ExpiringBatchRisk[] = [];

    materialMap.forEach(bucket => {
      const dailyConsumption = bucket.totalWindowConsumption / windowDays;
      const monthlyConsumption = dailyConsumption * 30;

      let trend: PurchaseTrend = 'Sem histórico';
      let trendPct: number | null = null;
      if (bucket.totalWindowConsumption > 0) {
        if (bucket.firstHalfConsumption === 0 && bucket.secondHalfConsumption > 0) {
          trend = 'Subindo';
          trendPct = 100;
        } else if (bucket.firstHalfConsumption > 0) {
          const pct = ((bucket.secondHalfConsumption - bucket.firstHalfConsumption) / bucket.firstHalfConsumption) * 100;
          trendPct = Math.round(pct);
          if (pct >= 15) trend = 'Subindo';
          else if (pct <= -15) trend = 'Caindo';
          else trend = 'Estável';
        }
      }

      const periodDemand = Math.ceil(dailyConsumption * horizonDays);
      let safetyStock = 0;
      if (safetyMargin === '10%') safetyStock = Math.ceil(periodDemand * 0.10);
      else if (safetyMargin === '20%') safetyStock = Math.ceil(periodDemand * 0.20);
      else if (safetyMargin === '30d') safetyStock = Math.ceil(dailyConsumption * 30);
      else if (safetyMargin === '60d') safetyStock = Math.ceil(dailyConsumption * 60);

      const totalNeed = periodDemand + safetyStock;
      const suggestedQty = Math.max(0, totalNeed - bucket.validStock);
      const coverageDays = dailyConsumption > 0 ? bucket.validStock / dailyConsumption : null;

      let urgency: PurchaseUrgency = 'SEGURO';
      if (bucket.validStock === 0 && dailyConsumption > 0) {
        urgency = 'ZERADO';
      } else if (suggestedQty > 0 && coverageDays !== null && coverageDays <= 30) {
        urgency = 'URGENTE';
      } else if (suggestedQty > 0) {
        urgency = 'PROGRAMAR';
      }

      // FEFO Simulation
      const sortedValidBatches = [...bucket.validBatches].sort((a, b) => {
        if (!a.expiryDate && !b.expiryDate) return 0;
        if (!a.expiryDate) return 1;
        if (!b.expiryDate) return -1;
        return a.expiryDate.getTime() - b.expiryDate.getTime();
      });

      const expiringBatchesAtRisk: ExpiringBatchRisk[] = [];
      let cumulativeDays = 0;

      sortedValidBatches.forEach(({ batch, expiryDate }) => {
        const bQty = Number(batch.quantity) || 0;
        if (bQty <= 0) return;
        const bPrice = (Number(batch.unit_price) || 0) > 0 ? Number(batch.unit_price) : bucket.lastNonZeroPrice;

        if (!expiryDate) {
          if (dailyConsumption > 0) {
            cumulativeDays += bQty / dailyConsumption;
          }
          return;
        }

        const daysToExpiry = Math.max(0, differenceInCalendarDays(startOfDay(expiryDate), todayStart));
        if (dailyConsumption > 0) {
          const availableDaysForBatch = Math.max(0, daysToExpiry - cumulativeDays);
          const maxConsumable = availableDaysForBatch * dailyConsumption;

          if (bQty > maxConsumable) {
            const atRiskQty = Math.max(1, Math.round((bQty - maxConsumable) * 100) / 100);
            const riskVal = atRiskQty * bPrice;
            const riskItem: ExpiringBatchRisk = {
              itemId: batch.id,
              materialKey: bucket.materialKey,
              materialName: bucket.name,
              category: bucket.category,
              supplier: batch.supplier || bucket.supplier,
              batchNumber: batch.batch_number || 'Sem lote',
              expiryDate: batch.expiry_date || '',
              daysToExpiry,
              batchQuantity: bQty,
              atRiskQty,
              unitPrice: bPrice,
              atRiskValue: riskVal,
              unitMeasure: bucket.unitMeasure,
              reason: `Consumo estimado de ${formatNumber(maxConsumable, 0)} un. antes do vencimento`
            };
            expiringBatchesAtRisk.push(riskItem);
            if (!hiddenKeysSet.has(bucket.materialKey)) {
              collectedRisks.push(riskItem);
            }
            cumulativeDays += Math.min(bQty, maxConsumable) / dailyConsumption;
          } else {
            cumulativeDays += bQty / dailyConsumption;
          }
        } else if (daysToExpiry <= Math.max(horizonDays, 180)) {
          const riskVal = bQty * bPrice;
          const riskItem: ExpiringBatchRisk = {
            itemId: batch.id,
            materialKey: bucket.materialKey,
            materialName: bucket.name,
            category: bucket.category,
            supplier: batch.supplier || bucket.supplier,
            batchNumber: batch.batch_number || 'Sem lote',
            expiryDate: batch.expiry_date || '',
            daysToExpiry,
            batchQuantity: bQty,
            atRiskQty: bQty,
            unitPrice: bPrice,
            atRiskValue: riskVal,
            unitMeasure: bucket.unitMeasure,
            reason: 'Sem consumo registrado na janela histórica'
          };
          expiringBatchesAtRisk.push(riskItem);
          if (!hiddenKeysSet.has(bucket.materialKey)) {
            collectedRisks.push(riskItem);
          }
        }
      });

      const totalExpiryRiskValue = expiringBatchesAtRisk.reduce((sum, r) => sum + r.atRiskValue, 0);
      const annualizedValue = dailyConsumption * 365 * bucket.lastNonZeroPrice;

      rowsBeforeAbc.push({
        materialKey: bucket.materialKey,
        code: bucket.code,
        name: bucket.name,
        category: bucket.category,
        supplier: bucket.supplier,
        unitMeasure: bucket.unitMeasure,
        validStock: bucket.validStock,
        expiredStock: bucket.expiredStock,
        inTransitQty: inTransitByMaterial[bucket.materialKey] || 0,
        totalWindowConsumption: bucket.totalWindowConsumption,
        dailyConsumption,
        monthlyConsumption,
        firstHalfConsumption: bucket.firstHalfConsumption,
        secondHalfConsumption: bucket.secondHalfConsumption,
        trend,
        trendPct,
        periodDemand,
        safetyStock,
        totalNeed,
        suggestedQty,
        coverageDays,
        lastNonZeroPrice: bucket.lastNonZeroPrice,
        urgency,
        abcClass: 'C',
        annualizedValue,
        repressedDemand: bucket.repressedDemand,
        repressedRequestsCount: bucket.repressedRequestsSet.size,
        expiringBatchesAtRisk,
        totalExpiryRiskValue
      });
    });

    // 5. Automatic ABC Curve (only across active, non-hidden items)
    const activeRowsForAbc = rowsBeforeAbc.filter(r => !hiddenKeysSet.has(r.materialKey));
    const totalAnnualized = activeRowsForAbc.reduce((sum, r) => sum + r.annualizedValue, 0);
    const sortedForAbc = [...activeRowsForAbc].sort((a, b) => b.annualizedValue - a.annualizedValue);

    const abcAssign = new Map<string, PurchaseAbcClass>();
    let cumulativeSpend = 0;
    sortedForAbc.forEach(row => {
      if (totalAnnualized <= 0 || row.annualizedValue <= 0) {
        abcAssign.set(row.materialKey, 'C');
        return;
      }
      const prevPct = (cumulativeSpend / totalAnnualized) * 100;
      cumulativeSpend += row.annualizedValue;
      if (prevPct < 80) abcAssign.set(row.materialKey, 'A');
      else if (prevPct < 95) abcAssign.set(row.materialKey, 'B');
      else abcAssign.set(row.materialKey, 'C');
    });

    const finalRows = activeRowsForAbc.map(r => ({
      ...r,
      abcClass: abcAssign.get(r.materialKey) || 'C'
    }));

    return {
      planningRows: finalRows,
      allExpiringRisks: collectedRisks.sort((a, b) => a.daysToExpiry - b.daysToExpiry)
    };
  }, [
    items,
    transactions,
    requests,
    allRequestItems,
    today,
    windowDays,
    horizonDays,
    safetyMargin,
    locationFilter,
    hiddenKeysSet,
    inTransitByMaterial
  ]);

  // Unique category list for filter

  const availableCategories = useMemo(() => {
    const set = new Set<string>(categories);
    planningRows.forEach(r => {
      if (r.category) set.add(r.category);
    });
    return Array.from(set).sort((a, b) => a.localeCompare(b));
  }, [categories, planningRows]);

  const getPlannedQty = (row: MaterialPlanningRow): number =>
    customQuantities[row.materialKey] !== undefined ? customQuantities[row.materialKey] : row.suggestedQty;

  const isRowSelected = (row: MaterialPlanningRow): boolean => {
    if (deselectedKeys.has(row.materialKey)) return false;
    if (manualSelectedKeys.has(row.materialKey)) return true;
    return row.suggestedQty > 0;
  };

  const toggleRowSelected = (row: MaterialPlanningRow) => {
    const currentlySelected = isRowSelected(row);
    if (currentlySelected) {
      setDeselectedKeys(prev => new Set(prev).add(row.materialKey));
      setManualSelectedKeys(prev => {
        const next = new Set(prev);
        next.delete(row.materialKey);
        return next;
      });
    } else {
      setManualSelectedKeys(prev => new Set(prev).add(row.materialKey));
      setDeselectedKeys(prev => {
        const next = new Set(prev);
        next.delete(row.materialKey);
        return next;
      });
    }
  };

  // Filtered & Sorted Rows (category filter + lowest coverage / purchase priority first)
  const filteredRows = useMemo(() => {
    const list = planningRows.filter(row => {
      if (categoryFilter !== 'all' && row.category !== categoryFilter) return false;
      return true;
    });

    return [...list].sort((a, b) => {
      const aNeeds = a.suggestedQty > 0 ? 0 : 1;
      const bNeeds = b.suggestedQty > 0 ? 0 : 1;
      if (aNeeds !== bNeeds) return aNeeds - bNeeds;
      const ca = a.coverageDays === null ? Number.MAX_SAFE_INTEGER : a.coverageDays;
      const cb = b.coverageDays === null ? Number.MAX_SAFE_INTEGER : b.coverageDays;
      if (ca !== cb) return ca - cb;
      if (b.suggestedQty !== a.suggestedQty) return b.suggestedQty - a.suggestedQty;
      return a.name.localeCompare(b.name);
    });
  }, [planningRows, categoryFilter]);

  // Selected items & summary stats
  const selectedRows = useMemo(
    () => planningRows.filter(r => isRowSelected(r) && getPlannedQty(r) > 0),
    [planningRows, deselectedKeys, manualSelectedKeys, customQuantities]
  );

  const summaryStats = useMemo(() => {
    const count = selectedRows.length;
    const totalUnits = selectedRows.reduce((s, r) => s + getPlannedQty(r), 0);
    const totalCost = selectedRows.reduce((s, r) => s + getPlannedQty(r) * r.lastNonZeroPrice, 0);
    const zeroUrgentCount = planningRows.filter(r => r.urgency === 'ZERADO' || r.urgency === 'URGENTE').length;
    const noPriceDeficitCount = planningRows.filter(r => r.suggestedQty > 0 && r.lastNonZeroPrice <= 0).length;
    const repressedCount = planningRows.filter(r => r.repressedDemand > 0).length;
    const totalExpiryLossRisk = allExpiringRisks.reduce((s, r) => s + r.atRiskValue, 0);
    return {
      count,
      totalUnits,
      totalCost,
      zeroUrgentCount,
      noPriceDeficitCount,
      repressedCount,
      totalExpiryLossRisk
    };
  }, [selectedRows, planningRows, allExpiringRisks, customQuantities]);

  // Risk Radar datasets
  const zeroUrgentRisks = useMemo(
    () =>
      planningRows
        .filter(r => r.urgency === 'ZERADO' || r.urgency === 'URGENTE')
        .sort((a, b) => (a.coverageDays ?? 9999) - (b.coverageDays ?? 9999)),
    [planningRows]
  );

  const repressedRisks = useMemo(
    () =>
      planningRows
        .filter(r => r.repressedDemand > 0)
        .sort((a, b) => b.repressedDemand - a.repressedDemand),
    [planningRows]
  );

  const noPriceDeficitRisks = useMemo(
    () =>
      planningRows
        .filter(r => r.suggestedQty > 0 && r.lastNonZeroPrice <= 0)
        .sort((a, b) => b.suggestedQty - a.suggestedQty),
    [planningRows]
  );

  const allVisibleSelected =
    filteredRows.length > 0 && filteredRows.every(r => isRowSelected(r));

  const toggleAllVisibleSelection = () => {
    const nextManual = new Set(manualSelectedKeys);
    const nextDeselected = new Set(deselectedKeys);
    if (allVisibleSelected) {
      filteredRows.forEach(r => {
        nextManual.delete(r.materialKey);
        nextDeselected.add(r.materialKey);
      });
    } else {
      filteredRows.forEach(r => {
        nextManual.add(r.materialKey);
        nextDeselected.delete(r.materialKey);
      });
    }
    setManualSelectedKeys(nextManual);
    setDeselectedKeys(nextDeselected);
  };

  // Export helpers (works for current selection OR a saved plan)
  const buildPlanItemsFromCurrentSelection = (): PurchasePlanItem[] =>
    selectedRows.map(r => {
      const plannedQty = getPlannedQty(r);
      return {
        materialKey: r.materialKey,
        code: r.code || '',
        name: r.name,
        category: r.category,
        supplier: r.supplier,
        unitMeasure: r.unitMeasure,
        abcClass: r.abcClass,
        urgency: r.urgency,
        validStock: r.validStock,
        dailyConsumption: Number(r.dailyConsumption.toFixed(4)),
        monthlyConsumption: Number(r.monthlyConsumption.toFixed(2)),
        coverageDays: r.coverageDays !== null ? Math.round(r.coverageDays) : null,
        periodDemand: r.periodDemand,
        safetyStock: r.safetyStock,
        totalNeed: r.totalNeed,
        suggestedQty: r.suggestedQty,
        plannedQty,
        receivedQty: 0,
        unitPrice: r.lastNonZeroPrice,
        estimatedValue: plannedQty * r.lastNonZeroPrice,
        repressedDemand: r.repressedDemand,
        trend: r.trend,
        observation: (itemObservations[r.materialKey] || '').trim()
      };
    });

  const exportToPDF = (
    exportTitle: string,
    exportItems: PurchasePlanItem[],
    meta: {
      horizonLabel: string;
      horizonDays: number;
      windowDays: number;
      safetyMargin: string;
      protocol?: string;
      status?: string;
      observations?: string;
    }
  ) => {
    if (exportItems.length === 0) {
      showToast('Selecione ou inclua ao menos um item para exportar o PDF.', 'error');
      return;
    }
    try {
      const doc = new jsPDF({ orientation: 'landscape' });
      let currentY = 14;

      if (letterheadImage) {
        try {
          doc.addImage(letterheadImage, 'PNG', 14, currentY, 269, 24);
          currentY += 28;
        } catch {
          currentY += 4;
        }
      }

      doc.setFontSize(16);
      doc.setFont('helvetica', 'bold');
      doc.setTextColor(15, 23, 42);
      doc.text(exportTitle, 14, currentY);
      currentY += 6;

      doc.setFontSize(9);
      doc.setFont('helvetica', 'normal');
      doc.setTextColor(71, 85, 105);
      const marginDesc =
        meta.safetyMargin === '0%' ? 'Sem margem (0%)' :
        meta.safetyMargin === '30d' ? '+30 dias de cobertura' :
        meta.safetyMargin === '60d' ? '+60 dias de cobertura' : `+${meta.safetyMargin}`;
      doc.text(
        `Gerado em ${format(new Date(), 'dd/MM/yyyy HH:mm')}  |  Horizonte: ${meta.horizonLabel} (${meta.horizonDays} dias)  |  Base de Consumo: ${meta.windowDays} dias  |  Segurança: ${marginDesc}${meta.protocol ? `  |  Protocolo: ${meta.protocol}` : ''}${meta.status ? `  |  Status: ${meta.status}` : ''}`,
        14,
        currentY
      );
      currentY += 6;

      const totalUnits = exportItems.reduce((s, i) => s + i.plannedQty, 0);
      const totalValue = exportItems.reduce((s, i) => s + i.estimatedValue, 0);
      const urgentCount = exportItems.filter(i => i.urgency === 'ZERADO' || i.urgency === 'URGENTE').length;
      const classACount = exportItems.filter(i => i.abcClass === 'A').length;

      doc.setFillColor(248, 250, 252);
      doc.setDrawColor(226, 232, 240);
      doc.rect(14, currentY, 269, 14, 'FD');
      doc.setFont('helvetica', 'bold');
      doc.setFontSize(9);
      doc.setTextColor(15, 23, 42);
      doc.text(
        `Resumo Executivo:  ${exportItems.length} itens   ·   ${formatNumber(totalUnits)} unidades   ·   Custo Total Estimado: ${formatCurrency(totalValue)}   ·   Itens Críticos (Zerado/Urgente): ${urgentCount}   ·   Classe A: ${classACount}`,
        18,
        currentY + 9
      );
      currentY += 18;

      if (meta.observations) {
        doc.setFont('helvetica', 'italic');
        doc.setFontSize(8.5);
        doc.setTextColor(71, 85, 105);
        doc.text(`Observações: ${meta.observations}`, 14, currentY);
        currentY += 6;
      }

      const body = exportItems.map((it, idx) => [
        String(idx + 1),
        it.name,
        it.category,
        it.supplier,
        it.abcClass,
        it.urgency,
        `${formatNumber(it.validStock)}`,
        formatNumber(it.monthlyConsumption, 1),
        it.coverageDays === null ? 'Sem cons.' : `${it.coverageDays}d`,
        `${formatNumber(it.suggestedQty)}`,
        `${formatNumber(it.plannedQty)}`,
        it.unitMeasure,
        it.unitPrice > 0 ? formatCurrency(it.unitPrice) : 'Sem preço',
        it.unitPrice > 0 ? formatCurrency(it.estimatedValue) : 'R$ 0,00',
        it.observation || '-'
      ]);

      autoTable(doc, {
        startY: currentY,
        head: [[
          '#', 'Material', 'Categoria', 'Fornecedor', 'ABC', 'Urgência',
          'Est. Válido', 'Cons/Mês', 'Cobertura', 'Sugerida', 'Qtd. Comprar',
          'Unidade', 'Preço Unit.', 'Valor Est.', 'Observação'
        ]],
        body,
        theme: 'grid',
        styles: { fontSize: 7.2, cellPadding: 2, textColor: [30, 41, 59] },
        headStyles: { fillColor: [30, 58, 138], textColor: [255, 255, 255], fontStyle: 'bold', fontSize: 7.2 },
        alternateRowStyles: { fillColor: [248, 250, 252] },
        margin: { left: 14, right: 14 }
      });

      const safeFileName = exportTitle
        .normalize('NFD')
        .replace(/[\u0300-\u036f]/g, '')
        .replace(/[^a-zA-Z0-9_-]+/g, '_');
      doc.save(`${safeFileName}_${format(new Date(), 'yyyyMMdd_HHmm')}.pdf`);
      showToast('PDF do planejamento gerado com sucesso!', 'success');
    } catch (err) {
      console.error('Erro ao exportar PDF de planejamento:', err);
      showToast('Erro ao gerar PDF do planejamento.', 'error');
    }
  };

  const exportToExcel = (exportTitle: string, exportItems: PurchasePlanItem[]) => {
    if (exportItems.length === 0) {
      showToast('Selecione ou inclua ao menos um item para exportar o Excel.', 'error');
      return;
    }
    try {
      const sheet1Rows = exportItems.map(it => ({
        'Material': it.name,
        'Código': it.code || '',
        'Categoria': it.category,
        'Fornecedor': it.supplier,
        'Classe ABC': it.abcClass,
        'Urgência': it.urgency,
        'Tendência': it.trend,
        'Estoque Válido': it.validStock,
        'Consumo Diário': Number(it.dailyConsumption.toFixed(2)),
        'Consumo Mensal': Number(it.monthlyConsumption.toFixed(2)),
        'Cobertura (dias)': it.coverageDays === null ? 'Sem consumo' : it.coverageDays,
        'Demanda Período': it.periodDemand,
        'Estoque Segurança': it.safetyStock,
        'Necessidade Total': it.totalNeed,
        'Qtd. Sugerida': it.suggestedQty,
        'Qtd. a Comprar': it.plannedQty,
        'Qtd. Recebida': it.receivedQty,
        'Em Trânsito': Math.max(0, it.plannedQty - it.receivedQty),
        'Unidade': it.unitMeasure,
        'Último Preço Unit. (R$)': it.unitPrice,
        'Valor Estimado (R$)': Number(it.estimatedValue.toFixed(2)),
        'Demanda Reprimida': it.repressedDemand,
        'Observação': it.observation || ''
      }));

      // Summary by supplier
      const supMap: Record<string, { items: number; units: number; cost: number }> = {};
      let grandCost = 0;
      exportItems.forEach(it => {
        const sup = it.supplier || 'Não informado';
        if (!supMap[sup]) supMap[sup] = { items: 0, units: 0, cost: 0 };
        supMap[sup].items += 1;
        supMap[sup].units += it.plannedQty;
        supMap[sup].cost += it.estimatedValue;
        grandCost += it.estimatedValue;
      });

      const sheet2Rows = Object.entries(supMap)
        .sort((a, b) => b[1].cost - a[1].cost)
        .map(([supplier, stats]) => ({
          'Fornecedor': supplier,
          'Qtd. de Itens': stats.items,
          'Total de Unidades': stats.units,
          'Valor Total Estimado (R$)': Number(stats.cost.toFixed(2)),
          '% do Orçamento': grandCost > 0 ? `${((stats.cost / grandCost) * 100).toFixed(1)}%` : '0%'
        }));

      const wb = XLSX.utils.book_new();
      const ws1 = XLSX.utils.json_to_sheet(sheet1Rows);
      const ws2 = XLSX.utils.json_to_sheet(sheet2Rows);
      XLSX.utils.book_append_sheet(wb, ws1, 'Lista de Compras');
      XLSX.utils.book_append_sheet(wb, ws2, 'Resumo por Fornecedor');

      const safeFileName = exportTitle
        .normalize('NFD')
        .replace(/[\u0300-\u036f]/g, '')
        .replace(/[^a-zA-Z0-9_-]+/g, '_');
      XLSX.writeFile(wb, `${safeFileName}_${format(new Date(), 'yyyyMMdd_HHmm')}.xlsx`);
      showToast('Planilha Excel (.xlsx) gerada com sucesso!', 'success');
    } catch (err) {
      console.error('Erro ao exportar Excel:', err);
      showToast('Erro ao gerar planilha Excel.', 'error');
    }
  };

  const handleOpenSaveModal = () => {
    if (!canEdit) return;
    if (selectedRows.length === 0) {
      showToast('Selecione pelo menos um item com quantidade maior que zero para salvar o plano.', 'error');
      return;
    }
    setPlanTitle(`Plano de Compras - ${horizonLabel}`);
    setPlanProtocol('');
    setPlanStatus('Rascunho');
    setPlanObservations('');
    setShowSaveModal(true);
  };

  const handleConfirmSavePlan = async (e: React.FormEvent) => {
    e.preventDefault();
    if (!canEdit || isSavingPlan) return;
    const trimmedTitle = planTitle.trim();
    if (!trimmedTitle) {
      showToast('Informe um título para o plano.', 'error');
      return;
    }
    const itemsToSave = buildPlanItemsFromCurrentSelection();
    if (itemsToSave.length === 0) {
      showToast('Nenhum item válido selecionado.', 'error');
      return;
    }

    setIsSavingPlan(true);
    try {
      await onSavePlan({
        title: trimmedTitle,
        protocol: planProtocol.trim(),
        status: planStatus,
        observations: planObservations.trim(),
        horizonMonth,
        horizonDays,
        windowDays,
        safetyMargin,
        locationFilter,
        totalItems: itemsToSave.length,
        totalUnits: itemsToSave.reduce((s, i) => s + i.plannedQty, 0),
        totalEstimatedCost: itemsToSave.reduce((s, i) => s + i.estimatedValue, 0),
        items: itemsToSave
      });
      setShowSaveModal(false);
      setSubTab('plans');
    } finally {
      setIsSavingPlan(false);
    }
  };

  const getDraftReceiptsForPlan = (plan: PurchasePlan): Record<string, number> => {
    if (planReceiptDrafts[plan.id]) return planReceiptDrafts[plan.id];
    const initial: Record<string, number> = {};
    plan.items.forEach(it => {
      initial[it.materialKey] = Number(it.receivedQty) || 0;
    });
    return initial;
  };

  const handleReceiptDraftChange = (plan: PurchasePlan, materialKey: string, val: number) => {
    const base = getDraftReceiptsForPlan(plan);
    setPlanReceiptDrafts(prev => ({
      ...prev,
      [plan.id]: {
        ...base,
        [materialKey]: Math.max(0, val)
      }
    }));
  };

  const handleSavePlanReceipts = async (plan: PurchasePlan, markAllComplete = false) => {
    if (!canEdit) return;
    const drafts = getDraftReceiptsForPlan(plan);
    const updatedItems = plan.items.map(it => {
      const nextReceived = markAllComplete
        ? it.plannedQty
        : Math.min(it.plannedQty, Math.max(0, Number(drafts[it.materialKey] ?? it.receivedQty) || 0));
      return { ...it, receivedQty: nextReceived };
    });

    const allReceived = updatedItems.every(it => it.receivedQty >= it.plannedQty);
    const nextStatus: PurchasePlanStatus | undefined =
      allReceived && plan.status !== 'Cancelado' ? 'Concluído' : undefined;

    await onUpdatePlanItemsReceipt(plan.id, updatedItems, nextStatus);
    setPlanReceiptDrafts(prev => {
      const next = { ...prev };
      delete next[plan.id];
      return next;
    });
  };

  const renderUrgencyLabel = (u: PurchaseUrgency) => {
    if (u === 'ZERADO') return <span className="text-rose-700 font-extrabold">ZERADO</span>;
    if (u === 'URGENTE') return <span className="text-amber-700 font-extrabold">URGENTE</span>;
    if (u === 'PROGRAMAR') return <span className="text-blue-700 font-bold">PROGRAMAR</span>;
    return <span className="text-emerald-700 font-semibold">SEGURO</span>;
  };

  const renderTrendLabel = (trend: PurchaseTrend, pct: number | null) => {
    if (trend === 'Subindo') {
      return (
        <span className="inline-flex items-center gap-1 text-rose-700 font-semibold text-xs tabular-nums">
          <TrendingUp size={13} /> Subindo {pct !== null ? `(+${pct}%)` : ''}
        </span>
      );
    }
    if (trend === 'Caindo') {
      return (
        <span className="inline-flex items-center gap-1 text-emerald-700 font-semibold text-xs tabular-nums">
          <TrendingDown size={13} /> Caindo {pct !== null ? `(${pct}%)` : ''}
        </span>
      );
    }
    if (trend === 'Estável') {
      return (
        <span className="inline-flex items-center gap-1 text-slate-600 font-medium text-xs tabular-nums">
          <Minus size={13} /> Estável {pct !== null ? `(${pct >= 0 ? '+' : ''}${pct}%)` : ''}
        </span>
      );
    }
    return <span className="text-slate-400 text-xs">Sem histórico</span>;
  };

  return (
    <div className="w-full space-y-6">
      {/* Parameter Header & Sub-tab Bar */}
      <div className="w-full bg-white rounded-3xl border border-slate-200 p-6 space-y-5">
        <div className="flex flex-col xl:flex-row xl:items-center justify-between gap-4 border-b border-slate-100 pb-5">
          <div>
            <h2 className="text-xl font-extrabold text-slate-900 tracking-tight">
              Planejamento de Compras
            </h2>
            <p className="text-xs text-slate-500 mt-1 flex flex-wrap items-center gap-x-2 gap-y-1 tabular-nums">
              <span>Projeção até {horizonLabel} ({horizonDays} dias corridos)</span>
              <span aria-hidden="true">·</span>
              <span>Janela histórica de {windowDays} dias</span>
              {isDirector && (
                <>
                  <span aria-hidden="true">·</span>
                  <span className="text-sky-700 font-semibold">Modo consulta gerencial</span>
                </>
              )}
            </p>
          </div>

          {/* 4 Sub-tabs */}
          <div className="flex flex-wrap items-center gap-1 p-1 bg-slate-100 rounded-xl border border-slate-200/70">
            <button
              type="button"
              onClick={() => setSubTab('analysis')}
              className={`px-3.5 py-2 rounded-lg text-xs font-bold transition-colors whitespace-nowrap shrink-0 flex items-center gap-1.5 ${
                subTab === 'analysis' ? 'bg-white text-slate-900 shadow-sm' : 'text-slate-600 hover:text-slate-900'
              }`}
            >
              <ShoppingCart size={14} />
              <span>Análise e Sugestão</span>
            </button>
            <button
              type="button"
              onClick={() => setSubTab('risks')}
              className={`px-3.5 py-2 rounded-lg text-xs font-bold transition-colors whitespace-nowrap shrink-0 flex items-center gap-1.5 ${
                subTab === 'risks' ? 'bg-white text-slate-900 shadow-sm' : 'text-slate-600 hover:text-slate-900'
              }`}
            >
              <AlertTriangle size={14} className={summaryStats.zeroUrgentCount > 0 ? 'text-rose-600' : ''} />
              <span>Radar de Riscos</span>
              <span className="text-[11px] font-mono tabular-nums text-slate-500">
                ({zeroUrgentRisks.length + allExpiringRisks.length + repressedRisks.length + noPriceDeficitRisks.length})
              </span>
            </button>
            <button
              type="button"
              onClick={() => setSubTab('plans')}
              className={`px-3.5 py-2 rounded-lg text-xs font-bold transition-colors whitespace-nowrap shrink-0 flex items-center gap-1.5 ${
                subTab === 'plans' ? 'bg-white text-slate-900 shadow-sm' : 'text-slate-600 hover:text-slate-900'
              }`}
            >
              <ClipboardList size={14} />
              <span>Pedidos e Planos Salvos</span>
              <span className="text-[11px] font-mono tabular-nums text-slate-500">({savedPlans.length})</span>
            </button>
            <button
              type="button"
              onClick={() => setSubTab('hidden')}
              className={`px-3.5 py-2 rounded-lg text-xs font-bold transition-colors whitespace-nowrap shrink-0 flex items-center gap-1.5 ${
                subTab === 'hidden' ? 'bg-white text-slate-900 shadow-sm' : 'text-slate-600 hover:text-slate-900'
              }`}
            >
              <EyeOff size={14} />
              <span>Itens Ocultos / Descontinuados</span>
              <span className="text-[11px] font-mono tabular-nums text-slate-500">({hiddenItems.length})</span>
            </button>
          </div>
        </div>

        {/* Configurable Calculation Parameters */}
        <div className="w-full grid grid-cols-1 md:grid-cols-2 lg:grid-cols-4 gap-4">
          {/* Horizonte Alvo (Mês + Ano) */}
          <div className="min-w-0">
            <label className="block text-xs font-bold text-slate-600 mb-1.5">
              Horizonte Alvo (Mês / Ano)
            </label>
            <div className="grid grid-cols-2 gap-2">
              <select
                value={selMonth}
                onChange={e => {
                  const m = Number(e.target.value);
                  const nextY = selYear === today.getFullYear() && m < today.getMonth() + 1 ? selYear + 1 : selYear;
                  setHorizonMonth(`${nextY}-${String(m).padStart(2, '0')}`);
                }}
                className="w-full min-w-0 px-3 py-2 bg-slate-50 border border-slate-200 rounded-xl text-xs font-bold text-slate-800 focus:outline-none focus:ring-2 focus:ring-blue-500/20"
              >
                {MONTH_NAMES.map((mName, idx) => {
                  const mNum = idx + 1;
                  const disabled = selYear === today.getFullYear() && mNum < today.getMonth() + 1;
                  return (
                    <option key={mName} value={mNum} disabled={disabled}>
                      {mName}
                    </option>
                  );
                })}
              </select>
              <select
                value={selYear}
                onChange={e => {
                  const y = Number(e.target.value);
                  const m = y === today.getFullYear() && selMonth < today.getMonth() + 1 ? today.getMonth() + 1 : selMonth;
                  setHorizonMonth(`${y}-${String(m).padStart(2, '0')}`);
                }}
                className="w-full min-w-0 px-3 py-2 bg-slate-50 border border-slate-200 rounded-xl text-xs font-bold text-slate-800 focus:outline-none focus:ring-2 focus:ring-blue-500/20 tabular-nums"
              >
                {[0, 1, 2, 3, 4, 5].map(offset => {
                  const y = today.getFullYear() + offset;
                  return <option key={y} value={y}>{y}</option>;
                })}
              </select>
            </div>
            <p className="text-[11px] text-slate-500 mt-1 tabular-nums">
              {horizonDays} dias corridos até {format(horizonEndDate, 'dd/MM/yyyy')}
            </p>
          </div>

          {/* Base de Consumo */}
          <div className="min-w-0">
            <label className="block text-xs font-bold text-slate-600 mb-1.5">
              Base de Consumo (Janela Histórica)
            </label>
            <div className="grid grid-cols-3 gap-1 p-1 bg-slate-100 rounded-xl border border-slate-200/70">
              {([90, 180, 365] as const).map(days => (
                <button
                  key={days}
                  type="button"
                  onClick={() => setWindowDays(days)}
                  className={`py-1.5 px-2 rounded-lg text-xs font-bold transition-colors whitespace-nowrap tabular-nums ${
                    windowDays === days ? 'bg-white text-slate-900 shadow-sm' : 'text-slate-600 hover:text-slate-900'
                  }`}
                >
                  {days} dias
                </button>
              ))}
            </div>
            <p className="text-[11px] text-slate-500 mt-1">
              Apenas consumo interno real dos setores
            </p>
          </div>

          {/* Estoque de Segurança */}
          <div className="min-w-0">
            <label className="block text-xs font-bold text-slate-600 mb-1.5">
              Estoque de Segurança (Margem)
            </label>
            <select
              value={safetyMargin}
              onChange={e => setSafetyMargin(e.target.value as PurchaseSafetyMargin)}
              className="w-full px-3 py-2 bg-slate-50 border border-slate-200 rounded-xl text-xs font-bold text-slate-800 focus:outline-none focus:ring-2 focus:ring-blue-500/20"
            >
              <option value="0%">Sem margem (0%)</option>
              <option value="10%">+10% sobre demanda do período</option>
              <option value="20%">+20% sobre demanda do período</option>
              <option value="30d">+30 dias de cobertura</option>
              <option value="60d">+60 dias de cobertura</option>
            </select>
            <p className="text-[11px] text-slate-500 mt-1">
              Soma à demanda projetada na sugestão
            </p>
          </div>

          {/* Categoria */}
          <div className="min-w-0">
            <label className="block text-xs font-bold text-slate-600 mb-1.5">
              Categoria
            </label>
            <select
              value={categoryFilter}
              onChange={e => setCategoryFilter(e.target.value)}
              className="w-full px-3 py-2 bg-slate-50 border border-slate-200 rounded-xl text-xs font-bold text-slate-800 focus:outline-none focus:ring-2 focus:ring-blue-500/20"
            >
              <option value="all">Todas Categorias</option>
              {availableCategories.map(cat => (
                <option key={cat} value={cat}>{cat}</option>
              ))}
            </select>
            <p className="text-[11px] text-slate-500 mt-1">
              Filtrar materiais por categoria
            </p>
          </div>
        </div>
      </div>

      {/* ==================== SUB-TAB 1: ANÁLISE E SUGESTÃO ==================== */}
      {subTab === 'analysis' && (
        <div className="space-y-4">
          {/* Summary Bar */}
          <div className="bg-white rounded-3xl border border-slate-200 px-6 py-4 flex flex-col lg:flex-row lg:items-center justify-between gap-5">
            <div className="flex flex-wrap items-center gap-6 sm:gap-8">
              <div>
                <p className="text-xs font-semibold text-slate-500">Itens Selecionados</p>
                <p className="text-2xl font-extrabold text-slate-900 tracking-tight tabular-nums mt-0.5">
                  {formatNumber(summaryStats.count)}
                </p>
              </div>
              <div className="h-10 w-px bg-slate-200 hidden sm:block" />
              <div>
                <p className="text-xs font-semibold text-slate-500">Total de Unidades</p>
                <p className="text-2xl font-extrabold text-slate-900 tracking-tight tabular-nums mt-0.5">
                  {formatNumber(summaryStats.totalUnits)}
                </p>
              </div>
              <div className="h-10 w-px bg-slate-200 hidden sm:block" />
              <div>
                <p className="text-xs font-semibold text-slate-500">Custo Total Estimado</p>
                <p className="text-2xl font-extrabold text-emerald-700 tracking-tight tabular-nums mt-0.5">
                  {formatCurrency(summaryStats.totalCost)}
                </p>
              </div>
            </div>

            <div className="flex flex-wrap items-center gap-2.5">
              {canEdit && (
                <button
                  type="button"
                  onClick={handleOpenSaveModal}
                  className="px-4 py-2.5 bg-blue-600 hover:bg-blue-700 text-white rounded-xl text-xs font-bold flex items-center gap-2 transition-colors whitespace-nowrap shrink-0"
                >
                  <Save size={15} />
                  <span>Salvar Plano / Pedido</span>
                </button>
              )}
              <button
                type="button"
                onClick={() =>
                  exportToPDF(`Planejamento de Compras - ${horizonLabel}`, buildPlanItemsFromCurrentSelection(), {
                    horizonLabel,
                    horizonDays,
                    windowDays,
                    safetyMargin
                  })
                }
                className="px-4 py-2.5 bg-slate-50 hover:bg-slate-100 text-slate-700 border border-slate-200 rounded-xl text-xs font-bold flex items-center gap-2 transition-colors whitespace-nowrap shrink-0"
              >
                <Download size={15} />
                <span>Exportar PDF</span>
              </button>
              <button
                type="button"
                onClick={() => exportToExcel(`Planejamento_Compras_${horizonMonth}`, buildPlanItemsFromCurrentSelection())}
                className="px-4 py-2.5 bg-emerald-50 hover:bg-emerald-100 text-emerald-800 border border-emerald-200 rounded-xl text-xs font-bold flex items-center gap-2 transition-colors whitespace-nowrap shrink-0"
              >
                <FileSpreadsheet size={15} />
                <span>Exportar Excel</span>
              </button>
            </div>
          </div>

          {/* Planning Table */}
          {filteredRows.length === 0 ? (
            <div className="bg-white rounded-3xl border border-slate-200 p-12 text-center">
              <ShoppingCart size={36} className="mx-auto text-slate-300 mb-3" />
              <p className="text-sm font-bold text-slate-700">Nenhum material encontrado nesta categoria</p>
              {categoryFilter !== 'all' && (
                <button
                  type="button"
                  onClick={() => setCategoryFilter('all')}
                  className="mt-4 px-4 py-2 bg-slate-900 text-white rounded-xl text-xs font-bold hover:bg-slate-800 transition-colors"
                >
                  Mostrar Todas as Categorias
                </button>
              )}
            </div>
          ) : (
            <div className="bg-white rounded-3xl border border-slate-200 overflow-hidden">
              <div className="overflow-x-auto w-full">
                <table className="w-full text-left border-collapse min-w-[1160px]">
                  <thead>
                    <tr className="bg-slate-50/80 border-b border-slate-200 text-[11px] font-bold text-slate-500 uppercase tracking-wider">
                      <th className="px-3 py-3 w-10 text-center">
                        <input
                          type="checkbox"
                          checked={allVisibleSelected}
                          onChange={toggleAllVisibleSelection}
                          className="w-4 h-4 rounded border-slate-300 text-blue-600 focus:ring-blue-500 cursor-pointer"
                          title="Selecionar ou desmarcar todos os materiais exibidos"
                          aria-label="Selecionar todos os materiais exibidos"
                        />
                      </th>
                      <th className="px-3 py-3">Material & Metadados</th>
                      <th className="px-3 py-3 text-center">ABC</th>
                      <th className="px-3 py-3">Urgência</th>
                      <th className="px-3 py-3 text-right">Est. Válido</th>
                      <th className="px-3 py-3 text-right">Cons. Diário / Mensal</th>
                      <th className="px-3 py-3">Tendência</th>
                      <th className="px-3 py-3 text-right">Cobertura</th>
                      <th className="px-3 py-3 text-right">Demanda + Seg.</th>
                      <th className="px-3 py-3 text-right">Sugestão</th>
                      <th className="px-3 py-3 text-right">Qtd. a Comprar</th>
                      <th className="px-3 py-3 text-right">Preço / Estimado</th>
                      <th className="px-3 py-3 text-right">Ações</th>
                    </tr>
                  </thead>
                  <tbody className="divide-y divide-slate-100 text-xs">
                    {filteredRows.map(row => {
                          const checked = isRowSelected(row);
                          const plannedQty = getPlannedQty(row);
                          const isEdited = customQuantities[row.materialKey] !== undefined && customQuantities[row.materialKey] !== row.suggestedQty;
                          const estimatedVal = plannedQty * row.lastNonZeroPrice;
                          const hasObs = Boolean((itemObservations[row.materialKey] || '').trim());

                          return (
                            <React.Fragment key={row.materialKey}>
                              <tr className={`hover:bg-slate-50/80 transition-colors ${!checked ? 'opacity-65' : ''}`}>
                                <td className="px-3 py-3 text-center align-top">
                                  <input
                                    type="checkbox"
                                    checked={checked}
                                    onChange={() => toggleRowSelected(row)}
                                    className="w-4 h-4 rounded border-slate-300 text-blue-600 focus:ring-blue-500 cursor-pointer mt-0.5"
                                    aria-label={`Selecionar ${row.name}`}
                                  />
                                </td>

                                <td className="px-3 py-3 align-top max-w-[260px]">
                                  <p className="font-bold text-slate-900 leading-snug">{row.name}</p>
                                  <div className="text-[11px] text-slate-500 mt-0.5 flex flex-wrap items-center gap-x-1.5 gap-y-0.5">
                                    {row.code && <span className="font-mono">Cód: {row.code}</span>}
                                    {row.code && <span aria-hidden="true">·</span>}
                                    <span>{row.category}</span>
                                    <span aria-hidden="true">·</span>
                                    <span className="truncate max-w-[140px]" title={row.supplier}>{row.supplier}</span>
                                    <span aria-hidden="true">·</span>
                                    <span>{row.unitMeasure}</span>
                                  </div>
                                  {(row.repressedDemand > 0 || row.inTransitQty > 0 || row.expiringBatchesAtRisk.length > 0 || row.expiredStock > 0) && (
                                    <div className="text-[11px] mt-1 flex flex-wrap items-center gap-x-2 gap-y-0.5 tabular-nums">
                                      {row.repressedDemand > 0 && (
                                        <span className="text-amber-700 font-semibold">
                                          Dem. reprimida: {formatNumber(row.repressedDemand)} un.
                                        </span>
                                      )}
                                      {row.inTransitQty > 0 && (
                                        <span className="text-indigo-700 font-semibold">
                                          Em trânsito: {formatNumber(row.inTransitQty)} un.
                                        </span>
                                      )}
                                      {row.expiringBatchesAtRisk.length > 0 && (
                                        <span className="text-rose-700 font-semibold">
                                          Risco venc.: {formatCurrency(row.totalExpiryRiskValue)}
                                        </span>
                                      )}
                                      {row.expiredStock > 0 && (
                                        <span className="text-slate-500">
                                          ({formatNumber(row.expiredStock)} un. vencidas descontadas)
                                        </span>
                                      )}
                                    </div>
                                  )}
                                  {hasObs && (
                                    <p className="text-[11px] text-blue-700 mt-1 italic">
                                      Obs: {itemObservations[row.materialKey]}
                                    </p>
                                  )}
                                </td>

                                <td className="px-3 py-3 text-center align-top font-mono font-bold text-slate-800">
                                  {row.abcClass}
                                </td>

                                <td className="px-3 py-3 align-top whitespace-nowrap">
                                  {renderUrgencyLabel(row.urgency)}
                                </td>

                                <td className="px-3 py-3 text-right align-top tabular-nums font-bold text-slate-900 whitespace-nowrap">
                                  {formatNumber(row.validStock)}
                                </td>

                                <td className="px-3 py-3 text-right align-top tabular-nums whitespace-nowrap">
                                  <div className="font-semibold text-slate-800">
                                    {formatNumber(row.dailyConsumption, 2)}/dia
                                  </div>
                                  <div className="text-[11px] text-slate-500">
                                    {formatNumber(row.monthlyConsumption, 1)}/mês
                                  </div>
                                </td>

                                <td className="px-3 py-3 align-top whitespace-nowrap">
                                  {renderTrendLabel(row.trend, row.trendPct)}
                                </td>

                                <td className="px-3 py-3 text-right align-top tabular-nums whitespace-nowrap">
                                  {row.coverageDays === null ? (
                                    <span className="text-slate-400">Sem consumo</span>
                                  ) : (
                                    <span
                                      className={`font-bold ${
                                        row.coverageDays <= 15
                                          ? 'text-rose-700'
                                          : row.coverageDays <= 30
                                            ? 'text-amber-700'
                                            : 'text-slate-800'
                                      }`}
                                    >
                                      {formatNumber(Math.round(row.coverageDays))} dias
                                    </span>
                                  )}
                                </td>

                                <td className="px-3 py-3 text-right align-top tabular-nums whitespace-nowrap">
                                  <div className="font-semibold text-slate-800">{formatNumber(row.totalNeed)}</div>
                                  <div className="text-[11px] text-slate-500">
                                    {formatNumber(row.periodDemand)} + {formatNumber(row.safetyStock)} seg.
                                  </div>
                                </td>

                                <td className="px-3 py-3 text-right align-top tabular-nums font-bold text-slate-700 whitespace-nowrap">
                                  {formatNumber(row.suggestedQty)}
                                </td>

                                <td className="px-3 py-3 text-right align-top whitespace-nowrap">
                                  <div className="inline-flex items-center justify-end gap-1">
                                    <input
                                      type="number"
                                      min={0}
                                      step={1}
                                      value={plannedQty}
                                      disabled={!canEdit}
                                      onChange={e => {
                                        const val = Math.max(0, Math.floor(Number(e.target.value) || 0));
                                        setCustomQuantities(prev => ({ ...prev, [row.materialKey]: val }));
                                        if (val > 0 && !checked) toggleRowSelected(row);
                                      }}
                                      className={`w-20 px-2 py-1 text-right font-mono font-bold rounded-lg border tabular-nums ${
                                        isEdited
                                          ? 'border-blue-400 bg-blue-50 text-blue-900'
                                          : 'border-slate-200 bg-white text-slate-900'
                                      } ${!canEdit ? 'opacity-70 cursor-not-allowed' : ''}`}
                                    />
                                    {canEdit && isEdited && (
                                      <button
                                        type="button"
                                        onClick={() =>
                                          setCustomQuantities(prev => {
                                            const next = { ...prev };
                                            delete next[row.materialKey];
                                            return next;
                                          })
                                        }
                                        title={`Restaurar sugestão original (${row.suggestedQty})`}
                                        className="p-1 text-blue-700 hover:bg-blue-50 rounded-md"
                                      >
                                        <RotateCcw size={13} />
                                      </button>
                                    )}
                                  </div>
                                </td>

                                <td className="px-3 py-3 text-right align-top tabular-nums whitespace-nowrap">
                                  <div className="font-bold text-slate-900">
                                    {row.lastNonZeroPrice > 0 ? formatCurrency(estimatedVal) : '---'}
                                  </div>
                                  <div className="text-[11px] text-slate-500">
                                    {row.lastNonZeroPrice > 0 ? (
                                      `${formatCurrency(row.lastNonZeroPrice)}/un`
                                    ) : (
                                      <span className="text-rose-600 font-semibold">Sem preço</span>
                                    )}
                                  </div>
                                </td>

                                <td className="px-3 py-3 text-right align-top whitespace-nowrap">
                                  <div className="inline-flex items-center gap-1">
                                    {canEdit && (
                                      <button
                                        type="button"
                                        onClick={() =>
                                          setEditingObsKey(editingObsKey === row.materialKey ? null : row.materialKey)
                                        }
                                        title="Adicionar observação ou justificativa"
                                        className={`px-2 py-1 rounded-lg text-[11px] font-bold border transition-colors ${
                                          hasObs
                                            ? 'border-blue-200 bg-blue-50 text-blue-700'
                                            : 'border-slate-200 text-slate-600 hover:bg-slate-100'
                                        }`}
                                      >
                                        Obs
                                      </button>
                                    )}
                                    {canEdit && (
                                      <button
                                        type="button"
                                        onClick={() => {
                                          setHideModalTarget({
                                            materialKey: row.materialKey,
                                            name: row.name,
                                            category: row.category
                                          });
                                          setHideReason('Item eventual / descontinuado');
                                        }}
                                        title="Ocultar material do planejamento automático"
                                        className="p-1.5 text-slate-400 hover:text-rose-600 hover:bg-rose-50 rounded-lg transition-colors"
                                      >
                                        <EyeOff size={14} />
                                      </button>
                                    )}
                                  </div>
                                </td>
                              </tr>
                              {editingObsKey === row.materialKey && canEdit && (
                                <tr className="bg-blue-50/40">
                                  <td colSpan={13} className="px-4 py-2.5">
                                    <div className="flex items-center gap-2">
                                      <span className="text-xs font-bold text-slate-700 whitespace-nowrap">
                                        Justificativa / Observação ({row.name}):
                                      </span>
                                      <input
                                        type="text"
                                        value={itemObservations[row.materialKey] || ''}
                                        onChange={e =>
                                          setItemObservations(prev => ({
                                            ...prev,
                                            [row.materialKey]: e.target.value
                                          }))
                                        }
                                        placeholder="Ex.: Aumento sazonal de atendimentos, troca de marca solicitada..."
                                        className="flex-1 px-3 py-1.5 bg-white border border-slate-200 rounded-lg text-xs text-slate-800"
                                        autoFocus
                                      />
                                      <button
                                        type="button"
                                        onClick={() => setEditingObsKey(null)}
                                        className="px-3 py-1.5 bg-slate-900 text-white rounded-lg text-xs font-bold"
                                      >
                                        Concluir
                                      </button>
                                    </div>
                                  </td>
                                </tr>
                              )}
                            </React.Fragment>
                          );
                        })}
                      </tbody>
                    </table>
                  </div>
                </div>
          )}
        </div>
      )}

      {/* ==================== SUB-TAB 2: RADAR DE RISCOS ==================== */}
      {subTab === 'risks' && (
        <div className="w-full space-y-6">
          {/* KPI Strip */}
          <div className="w-full grid grid-cols-1 md:grid-cols-2 lg:grid-cols-4 gap-4">
            <div className="bg-white p-5 rounded-2xl border border-slate-200">
              <p className="text-xs font-semibold text-slate-500">Zerados ou Urgentes (&le; 30d)</p>
              <p className="text-2xl font-extrabold text-rose-700 mt-1 tabular-nums">{zeroUrgentRisks.length}</p>
              <p className="text-[11px] text-slate-500 mt-1">Materiais com ruptura imediata ou crítica</p>
            </div>
            <div className="bg-white p-5 rounded-2xl border border-slate-200">
              <p className="text-xs font-semibold text-slate-500">Risco de Perda por Validade (FEFO)</p>
              <p className="text-2xl font-extrabold text-amber-700 mt-1 tabular-nums">
                {formatCurrency(summaryStats.totalExpiryLossRisk)}
              </p>
              <p className="text-[11px] text-slate-500 mt-1 tabular-nums">
                {allExpiringRisks.length} {allExpiringRisks.length === 1 ? 'lote em risco' : 'lotes em risco'} antes do consumo
              </p>
            </div>
            <div className="bg-white p-5 rounded-2xl border border-slate-200">
              <p className="text-xs font-semibold text-slate-500">Itens com Demanda Reprimida</p>
              <p className="text-2xl font-extrabold text-slate-900 mt-1 tabular-nums">{repressedRisks.length}</p>
              <p className="text-[11px] text-slate-500 mt-1">Solicitações não atendidas integralmente</p>
            </div>
            <div className="bg-white p-5 rounded-2xl border border-slate-200">
              <p className="text-xs font-semibold text-slate-500">Déficit sem Preço Cadastrado</p>
              <p className="text-2xl font-extrabold text-slate-900 mt-1 tabular-nums">{noPriceDeficitRisks.length}</p>
              <p className="text-[11px] text-slate-500 mt-1">Necessitam cotação para compor orçamento</p>
            </div>
          </div>

          {/* 1. Zerados / Urgentes */}
          <div className="bg-white rounded-3xl border border-slate-200 overflow-hidden">
            <div className="px-6 py-4 border-b border-slate-200 flex items-center justify-between">
              <div>
                <h3 className="text-sm font-extrabold text-slate-900">1. Itens Zerados e Urgentes (Cobertura &le; 30 dias)</h3>
                <p className="text-xs text-slate-500">Prioridade máxima de reposição considerando estoque válido atual</p>
              </div>
              <span className="text-xs font-mono font-bold text-rose-700 tabular-nums">{zeroUrgentRisks.length} itens</span>
            </div>
            {zeroUrgentRisks.length === 0 ? (
              <div className="p-8 text-center text-xs text-slate-500">Nenhum item zerado ou com cobertura crítica no momento.</div>
            ) : (
              <div className="overflow-x-auto w-full">
                <table className="w-full text-left border-collapse text-xs">
                  <thead>
                    <tr className="bg-slate-50 border-b border-slate-200 text-[11px] font-bold text-slate-500 uppercase">
                      <th className="px-4 py-3">Material</th>
                      <th className="px-4 py-3">Situação</th>
                      <th className="px-4 py-3 text-right">Est. Válido</th>
                      <th className="px-4 py-3 text-right">Consumo/Dia</th>
                      <th className="px-4 py-3 text-right">Cobertura</th>
                      <th className="px-4 py-3 text-right">Sugestão Compra</th>
                      <th className="px-4 py-3 text-right">Em Trânsito</th>
                    </tr>
                  </thead>
                  <tbody className="divide-y divide-slate-100 tabular-nums">
                    {zeroUrgentRisks.map(r => (
                      <tr key={r.materialKey} className="hover:bg-slate-50">
                        <td className="px-4 py-3">
                          <span className="font-bold text-slate-900">{r.name}</span>
                          <span className="text-slate-500 ml-2 text-[11px]">· {r.category}</span>
                        </td>
                        <td className="px-4 py-3">{renderUrgencyLabel(r.urgency)}</td>
                        <td className="px-4 py-3 text-right font-bold">{formatNumber(r.validStock)} {r.unitMeasure}</td>
                        <td className="px-4 py-3 text-right">{formatNumber(r.dailyConsumption, 2)}</td>
                        <td className="px-4 py-3 text-right font-bold text-rose-700">
                          {r.coverageDays === null ? '---' : `${Math.round(r.coverageDays)} dias`}
                        </td>
                        <td className="px-4 py-3 text-right font-bold text-slate-900">{formatNumber(r.suggestedQty)}</td>
                        <td className="px-4 py-3 text-right text-indigo-700 font-semibold">
                          {r.inTransitQty > 0 ? `${formatNumber(r.inTransitQty)} un.` : '0'}
                        </td>
                      </tr>
                    ))}
                  </tbody>
                </table>
              </div>
            )}
          </div>

          {/* 2. Lotes com Risco de Vencer (FEFO) */}
          <div className="bg-white rounded-3xl border border-slate-200 overflow-hidden">
            <div className="px-6 py-4 border-b border-slate-200 flex items-center justify-between">
              <div>
                <h3 className="text-sm font-extrabold text-slate-900">2. Lotes com Risco de Vencimento Antes do Consumo (Simulação FEFO)</h3>
                <p className="text-xs text-slate-500">Quantidade projetada que não será consumida até a data de validade do lote</p>
              </div>
              <span className="text-xs font-mono font-bold text-amber-700 tabular-nums">
                Risco total: {formatCurrency(summaryStats.totalExpiryLossRisk)}
              </span>
            </div>
            {allExpiringRisks.length === 0 ? (
              <div className="p-8 text-center text-xs text-slate-500">Nenhum lote em risco de vencimento antes do consumo previsto.</div>
            ) : (
              <div className="overflow-x-auto w-full">
                <table className="w-full text-left border-collapse text-xs">
                  <thead>
                    <tr className="bg-slate-50 border-b border-slate-200 text-[11px] font-bold text-slate-500 uppercase">
                      <th className="px-4 py-3">Material</th>
                      <th className="px-4 py-3">Lote</th>
                      <th className="px-4 py-3">Validade</th>
                      <th className="px-4 py-3 text-right">Saldo do Lote</th>
                      <th className="px-4 py-3 text-right">Sobra Projetada</th>
                      <th className="px-4 py-3 text-right">Perda Est. (R$)</th>
                      <th className="px-4 py-3">Motivo / Simulação</th>
                    </tr>
                  </thead>
                  <tbody className="divide-y divide-slate-100 tabular-nums">
                    {allExpiringRisks.map(r => (
                      <tr key={r.itemId} className="hover:bg-slate-50">
                        <td className="px-4 py-3 font-bold text-slate-900">{r.materialName}</td>
                        <td className="px-4 py-3 font-mono text-slate-700">{r.batchNumber}</td>
                        <td className="px-4 py-3 whitespace-nowrap">
                          <span className="font-bold text-amber-700">{r.expiryDate}</span>
                          <span className="text-slate-500 ml-1.5">({r.daysToExpiry}d)</span>
                        </td>
                        <td className="px-4 py-3 text-right">{formatNumber(r.batchQuantity)}</td>
                        <td className="px-4 py-3 text-right font-bold text-rose-700">{formatNumber(r.atRiskQty, 0)}</td>
                        <td className="px-4 py-3 text-right font-bold text-rose-700">
                          {r.unitPrice > 0 ? formatCurrency(r.atRiskValue) : 'Sem preço'}
                        </td>
                        <td className="px-4 py-3 text-slate-600">{r.reason}</td>
                      </tr>
                    ))}
                  </tbody>
                </table>
              </div>
            )}
          </div>

          {/* 3. Demanda Reprimida & 4. Déficit sem Preço */}
          <div className="w-full grid grid-cols-1 lg:grid-cols-2 gap-6">
            <div className="w-full bg-white rounded-3xl border border-slate-200 overflow-hidden">
              <div className="px-6 py-4 border-b border-slate-200 flex items-center justify-between">
                <div>
                  <h3 className="text-sm font-extrabold text-slate-900">3. Demanda Reprimida dos Setores</h3>
                  <p className="text-xs text-slate-500">Solicitado menos atendido na janela de {windowDays} dias</p>
                </div>
                <span className="text-xs font-mono font-bold text-slate-700 tabular-nums">{repressedRisks.length} itens</span>
              </div>
              {repressedRisks.length === 0 ? (
                <div className="p-8 text-center text-xs text-slate-500">Nenhuma demanda reprimida identificada na janela histórica.</div>
              ) : (
                <div className="overflow-x-auto w-full">
                  <table className="w-full text-left border-collapse text-xs">
                    <thead>
                      <tr className="bg-slate-50 border-b border-slate-200 text-[11px] font-bold text-slate-500 uppercase">
                        <th className="px-4 py-2.5">Material</th>
                        <th className="px-4 py-2.5 text-right">Não Atendido</th>
                        <th className="px-4 py-2.5 text-right">Pedidos Afetados</th>
                        <th className="px-4 py-2.5 text-right">Est. Válido</th>
                      </tr>
                    </thead>
                    <tbody className="divide-y divide-slate-100 tabular-nums">
                      {repressedRisks.map(r => (
                        <tr key={r.materialKey} className="hover:bg-slate-50">
                          <td className="px-4 py-2.5 font-bold text-slate-900">{r.name}</td>
                          <td className="px-4 py-2.5 text-right font-bold text-amber-700">
                            {formatNumber(r.repressedDemand)} {r.unitMeasure}
                          </td>
                          <td className="px-4 py-2.5 text-right text-slate-600">{r.repressedRequestsCount}</td>
                          <td className="px-4 py-2.5 text-right font-semibold">{formatNumber(r.validStock)}</td>
                        </tr>
                      ))}
                    </tbody>
                  </table>
                </div>
              )}
            </div>

            <div className="bg-white rounded-3xl border border-slate-200 overflow-hidden">
              <div className="px-6 py-4 border-b border-slate-200 flex items-center justify-between">
                <div>
                  <h3 className="text-sm font-extrabold text-slate-900">4. Déficit sem Preço Unitário Cadastrado</h3>
                  <p className="text-xs text-slate-500">Itens com necessidade de compra sem preço unitário &gt; R$ 0,00</p>
                </div>
                <span className="text-xs font-mono font-bold text-slate-700 tabular-nums">{noPriceDeficitRisks.length} itens</span>
              </div>
              {noPriceDeficitRisks.length === 0 ? (
                <div className="p-8 text-center text-xs text-slate-500">Todos os itens com necessidade de compra possuem preço unitário cadastrado.</div>
              ) : (
                <div className="overflow-x-auto w-full">
                  <table className="w-full text-left border-collapse text-xs">
                    <thead>
                      <tr className="bg-slate-50 border-b border-slate-200 text-[11px] font-bold text-slate-500 uppercase">
                        <th className="px-4 py-2.5">Material</th>
                        <th className="px-4 py-2.5">Categoria</th>
                        <th className="px-4 py-2.5 text-right">Qtd. Sugerida</th>
                        <th className="px-4 py-2.5">Urgência</th>
                      </tr>
                    </thead>
                    <tbody className="divide-y divide-slate-100 tabular-nums">
                      {noPriceDeficitRisks.map(r => (
                        <tr key={r.materialKey} className="hover:bg-slate-50">
                          <td className="px-4 py-2.5 font-bold text-slate-900">{r.name}</td>
                          <td className="px-4 py-2.5 text-slate-600">{r.category}</td>
                          <td className="px-4 py-2.5 text-right font-bold">{formatNumber(r.suggestedQty)} {r.unitMeasure}</td>
                          <td className="px-4 py-2.5">{renderUrgencyLabel(r.urgency)}</td>
                        </tr>
                      ))}
                    </tbody>
                  </table>
                </div>
              )}
            </div>
          </div>
        </div>
      )}

      {/* ==================== SUB-TAB 3: PEDIDOS E PLANOS SALVOS ==================== */}
      {subTab === 'plans' && (
        <div className="space-y-4">
          {savedPlans.length === 0 ? (
            <div className="bg-white rounded-3xl border border-slate-200 p-12 text-center">
              <ClipboardList size={36} className="mx-auto text-slate-300 mb-3" />
              <p className="text-sm font-bold text-slate-700">Nenhum plano de compras salvo ainda</p>
              <p className="text-xs text-slate-500 mt-1">
                Selecione os materiais na aba "Análise e Sugestão" e clique em "Salvar Plano / Pedido" para acompanhar status e recebimentos.
              </p>
              <button
                type="button"
                onClick={() => setSubTab('analysis')}
                className="mt-4 px-4 py-2 bg-slate-900 text-white rounded-xl text-xs font-bold hover:bg-slate-800 transition-colors"
              >
                Ir para Análise e Sugestão
              </button>
            </div>
          ) : (
            savedPlans.map(plan => {
              const isExpanded = expandedPlanId === plan.id;
              const drafts = getDraftReceiptsForPlan(plan);
              const totalPlanned = plan.items.reduce((s, i) => s + (Number(i.plannedQty) || 0), 0);
              const totalReceived = plan.items.reduce((s, i) => s + (Number(i.receivedQty) || 0), 0);
              const totalTransit = Math.max(0, totalPlanned - totalReceived);
              const hasPendingReceiptChanges = plan.items.some(
                it => Number(drafts[it.materialKey] ?? it.receivedQty) !== Number(it.receivedQty || 0)
              );

              return (
                <div key={plan.id} className="bg-white rounded-3xl border border-slate-200 overflow-hidden">
                  <div className="p-5 flex flex-col lg:flex-row lg:items-center justify-between gap-4">
                    <div className="min-w-0">
                      <div className="flex flex-wrap items-center gap-x-2.5 gap-y-1">
                        <h3 className="text-base font-extrabold text-slate-900">{plan.title}</h3>
                        {plan.protocol && (
                          <span className="text-xs font-mono text-slate-500">· Protocolo: {plan.protocol}</span>
                        )}
                      </div>
                      <p className="text-xs text-slate-500 mt-1 flex flex-wrap items-center gap-x-2 gap-y-0.5 tabular-nums">
                        <span>Criado em {format(new Date(plan.createdAt), 'dd/MM/yyyy HH:mm')}</span>
                        <span aria-hidden="true">·</span>
                        <span>Horizonte: {plan.horizonMonth} ({plan.horizonDays}d)</span>
                        <span aria-hidden="true">·</span>
                        <span>{plan.totalItems} itens</span>
                        <span aria-hidden="true">·</span>
                        <span className="font-bold text-slate-800">{formatCurrency(plan.totalEstimatedCost)}</span>
                        <span aria-hidden="true">·</span>
                        <span className="font-semibold text-indigo-700">
                          Recebido: {formatNumber(totalReceived)}/{formatNumber(totalPlanned)} · Em trânsito: {formatNumber(totalTransit)} un.
                        </span>
                      </p>
                      {plan.observations && (
                        <p className="text-xs text-slate-600 mt-1 italic">{plan.observations}</p>
                      )}
                    </div>

                    <div className="flex flex-wrap items-center gap-2 shrink-0">
                      <select
                        value={plan.status}
                        disabled={!canEdit}
                        onChange={e => onUpdatePlanStatus(plan.id, e.target.value as PurchasePlanStatus)}
                        className={`px-3 py-2 rounded-xl border text-xs font-bold ${
                          plan.status === 'Concluído'
                            ? 'bg-emerald-50 border-emerald-200 text-emerald-800'
                            : plan.status === 'Cancelado'
                              ? 'bg-rose-50 border-rose-200 text-rose-800'
                              : plan.status === 'Aprovado/Empenhado'
                                ? 'bg-blue-50 border-blue-200 text-blue-800'
                                : plan.status === 'Enviado para Compras'
                                  ? 'bg-amber-50 border-amber-200 text-amber-800'
                                  : 'bg-slate-50 border-slate-200 text-slate-800'
                        } ${!canEdit ? 'opacity-80 cursor-not-allowed' : 'cursor-pointer'}`}
                      >
                        {PLAN_STATUS_OPTIONS.map(st => (
                          <option key={st} value={st}>{st}</option>
                        ))}
                      </select>

                      <button
                        type="button"
                        onClick={() =>
                          exportToPDF(plan.title, plan.items, {
                            horizonLabel: plan.horizonMonth,
                            horizonDays: plan.horizonDays,
                            windowDays: plan.windowDays,
                            safetyMargin: plan.safetyMargin,
                            protocol: plan.protocol,
                            status: plan.status,
                            observations: plan.observations
                          })
                        }
                        className="px-3 py-2 bg-slate-100 hover:bg-slate-200 text-slate-800 rounded-xl text-xs font-bold flex items-center gap-1.5 whitespace-nowrap"
                        title="Exportar este plano em PDF"
                      >
                        <Download size={14} /> PDF
                      </button>

                      <button
                        type="button"
                        onClick={() => exportToExcel(plan.title, plan.items)}
                        className="px-3 py-2 bg-emerald-50 hover:bg-emerald-100 text-emerald-800 rounded-xl text-xs font-bold flex items-center gap-1.5 whitespace-nowrap"
                        title="Exportar este plano em Excel"
                      >
                        <FileSpreadsheet size={14} /> Excel
                      </button>

                      {canEdit && (
                        <button
                          type="button"
                          onClick={() => setConfirmDeletePlanId(plan.id)}
                          className="p-2 text-slate-400 hover:text-rose-600 hover:bg-rose-50 rounded-xl transition-colors"
                          title="Excluir plano"
                        >
                          <Trash2 size={15} />
                        </button>
                      )}

                      <button
                        type="button"
                        onClick={() => setExpandedPlanId(isExpanded ? null : plan.id)}
                        className="px-3 py-2 bg-slate-900 hover:bg-slate-800 text-white rounded-xl text-xs font-bold flex items-center gap-1.5 whitespace-nowrap"
                      >
                        <span>{isExpanded ? 'Recolher' : 'Recebimento & Itens'}</span>
                        {isExpanded ? <ChevronUp size={14} /> : <ChevronDown size={14} />}
                      </button>
                    </div>
                  </div>

                  {isExpanded && (
                    <div className="border-t border-slate-200 bg-slate-50/40">
                      <div className="px-5 py-3 flex flex-wrap items-center justify-between gap-3 border-b border-slate-200 bg-slate-50">
                        <span className="text-xs font-bold text-slate-700">
                          Registro de Recebimento Parcial / Total por Item
                        </span>
                        {canEdit && (
                          <div className="flex flex-wrap items-center gap-2">
                            {hasPendingReceiptChanges && (
                              <button
                                type="button"
                                onClick={() => handleSavePlanReceipts(plan, false)}
                                className="px-3.5 py-1.5 bg-blue-600 hover:bg-blue-700 text-white rounded-lg text-xs font-bold flex items-center gap-1.5"
                              >
                                <Check size={14} /> Salvar Recebimentos
                              </button>
                            )}
                            {totalTransit > 0 && plan.status !== 'Cancelado' && (
                              <button
                                type="button"
                                onClick={() => handleSavePlanReceipts(plan, true)}
                                className="px-3.5 py-1.5 bg-emerald-600 hover:bg-emerald-700 text-white rounded-lg text-xs font-bold flex items-center gap-1.5"
                              >
                                <PackageCheck size={14} /> Receber Tudo ({formatNumber(totalPlanned)} un.)
                              </button>
                            )}
                          </div>
                        )}
                      </div>

                      <div className="overflow-x-auto w-full">
                        <table className="w-full text-left border-collapse text-xs">
                          <thead>
                            <tr className="bg-slate-100/70 border-b border-slate-200 text-[11px] font-bold text-slate-500 uppercase">
                              <th className="px-4 py-2.5">Material</th>
                              <th className="px-4 py-2.5">Fornecedor</th>
                              <th className="px-4 py-2.5 text-right">Qtd. Planejada</th>
                              <th className="px-4 py-2.5 text-right">Qtd. Recebida</th>
                              <th className="px-4 py-2.5 text-right">Em Trânsito</th>
                              <th className="px-4 py-2.5 text-right">Valor Estimado</th>
                              <th className="px-4 py-2.5">Obs. Item</th>
                            </tr>
                          </thead>
                          <tbody className="divide-y divide-slate-200/70 bg-white tabular-nums">
                            {plan.items.map(pi => {
                              const currentDraft = Number(drafts[pi.materialKey] ?? pi.receivedQty) || 0;
                              const inTransit = Math.max(0, pi.plannedQty - currentDraft);
                              return (
                                <tr key={pi.materialKey} className="hover:bg-slate-50">
                                  <td className="px-4 py-2.5">
                                    <p className="font-bold text-slate-900">{pi.name}</p>
                                    <p className="text-[11px] text-slate-500">{pi.category} · {pi.unitMeasure}</p>
                                  </td>
                                  <td className="px-4 py-2.5 text-slate-700">{pi.supplier}</td>
                                  <td className="px-4 py-2.5 text-right font-bold">{formatNumber(pi.plannedQty)}</td>
                                  <td className="px-4 py-2.5 text-right">
                                    {canEdit ? (
                                      <input
                                        type="number"
                                        min={0}
                                        max={pi.plannedQty}
                                        value={currentDraft}
                                        onChange={e =>
                                          handleReceiptDraftChange(
                                            plan,
                                            pi.materialKey,
                                            Math.min(pi.plannedQty, Math.max(0, Math.floor(Number(e.target.value) || 0)))
                                          )
                                        }
                                        className="w-20 px-2 py-1 text-right font-mono font-bold border border-slate-200 rounded-lg"
                                      />
                                    ) : (
                                      <span className="font-bold">{formatNumber(pi.receivedQty)}</span>
                                    )}
                                  </td>
                                  <td className="px-4 py-2.5 text-right font-bold text-indigo-700">
                                    {formatNumber(inTransit)}
                                  </td>
                                  <td className="px-4 py-2.5 text-right font-semibold">
                                    {pi.unitPrice > 0 ? formatCurrency(pi.estimatedValue) : 'Sem preço'}
                                  </td>
                                  <td className="px-4 py-2.5 text-slate-600">{pi.observation || '-'}</td>
                                </tr>
                              );
                            })}
                          </tbody>
                        </table>
                      </div>
                    </div>
                  )}
                </div>
              );
            })
          )}
        </div>
      )}

      {/* ==================== SUB-TAB 4: ITENS OCULTOS / DESCONTINUADOS ==================== */}
      {subTab === 'hidden' && (
        <div className="bg-white rounded-3xl border border-slate-200 overflow-hidden">
          <div className="px-6 py-4 border-b border-slate-200 flex items-center justify-between">
            <div>
              <h3 className="text-sm font-extrabold text-slate-900">Itens Ocultos / Descontinuados</h3>
              <p className="text-xs text-slate-500">
                Materiais removidos do cálculo automático de compras e da Curva ABC. Podem ser restaurados a qualquer momento.
              </p>
            </div>
            <span className="text-xs font-mono font-bold text-slate-600 tabular-nums">{hiddenItems.length} itens</span>
          </div>

          {hiddenItems.length === 0 ? (
            <div className="p-12 text-center">
              <Eye size={34} className="mx-auto text-slate-300 mb-3" />
              <p className="text-sm font-bold text-slate-700">Nenhum item oculto no planejamento</p>
              <p className="text-xs text-slate-500 mt-1">
                Você pode ocultar materiais ocasionais, substituídos ou descontinuados diretamente na tabela de Análise e Sugestão.
              </p>
            </div>
          ) : (
            <div className="overflow-x-auto w-full">
              <table className="w-full text-left border-collapse text-xs">
                <thead>
                  <tr className="bg-slate-50 border-b border-slate-200 text-[11px] font-bold text-slate-500 uppercase">
                    <th className="px-5 py-3">Material</th>
                    <th className="px-5 py-3">Categoria</th>
                    <th className="px-5 py-3">Motivo</th>
                    <th className="px-5 py-3">Ocultado em</th>
                    <th className="px-5 py-3 text-right">Ação</th>
                  </tr>
                </thead>
                <tbody className="divide-y divide-slate-100 tabular-nums">
                  {hiddenItems.map(h => (
                    <tr key={h.id} className="hover:bg-slate-50">
                      <td className="px-5 py-3 font-bold text-slate-900">{h.name}</td>
                      <td className="px-5 py-3 text-slate-600">{h.category || 'Outros'}</td>
                      <td className="px-5 py-3 text-slate-600">{h.reason || 'Ocultado manualmente'}</td>
                      <td className="px-5 py-3 text-slate-500">
                        {h.hiddenAt ? format(new Date(h.hiddenAt), 'dd/MM/yyyy HH:mm') : '---'}
                      </td>
                      <td className="px-5 py-3 text-right">
                        {canEdit ? (
                          <button
                            type="button"
                            onClick={() => onRestoreMaterial(h.id)}
                            className="px-3 py-1.5 bg-emerald-50 hover:bg-emerald-100 text-emerald-800 rounded-lg text-xs font-bold inline-flex items-center gap-1.5"
                          >
                            <RotateCcw size={13} /> Restaurar ao Planejamento
                          </button>
                        ) : (
                          <span className="text-slate-400">Somente leitura</span>
                        )}
                      </td>
                    </tr>
                  ))}
                </tbody>
              </table>
            </div>
          )}
        </div>
      )}

      {/* ==================== MODAL: SALVAR PLANO / PEDIDO ==================== */}
      {showSaveModal && (
        <div className="fixed inset-0 bg-black/45 backdrop-blur-sm z-[100] flex items-center justify-center p-4">
          <div className="bg-white w-full max-w-lg rounded-3xl p-6 sm:p-8 shadow-2xl border border-slate-200">
            <div className="flex items-center justify-between mb-5">
              <div>
                <h3 className="text-lg font-extrabold text-slate-900">Salvar Plano / Pedido de Compra</h3>
                <p className="text-xs text-slate-500 mt-0.5 tabular-nums">
                  {summaryStats.count} itens · {formatNumber(summaryStats.totalUnits)} unidades · {formatCurrency(summaryStats.totalCost)}
                </p>
              </div>
              <button
                type="button"
                onClick={() => setShowSaveModal(false)}
                className="p-2 text-slate-400 hover:text-slate-700 rounded-full hover:bg-slate-100"
              >
                <X size={18} />
              </button>
            </div>

            <form onSubmit={handleConfirmSavePlan} className="space-y-4">
              <div>
                <label className="block text-xs font-bold text-slate-700 mb-1">Título do Plano / Pedido *</label>
                <input
                  type="text"
                  required
                  value={planTitle}
                  onChange={e => setPlanTitle(e.target.value)}
                  placeholder="Ex.: Compra Trimestral Odontológico e Expediente"
                  className="w-full px-3.5 py-2.5 border border-slate-200 rounded-xl text-sm font-semibold text-slate-900 focus:outline-none focus:ring-2 focus:ring-blue-500/20"
                />
              </div>

              <div className="grid grid-cols-1 sm:grid-cols-2 gap-3">
                <div>
                  <label className="block text-xs font-bold text-slate-700 mb-1">Protocolo / Processo (opcional)</label>
                  <input
                    type="text"
                    value={planProtocol}
                    onChange={e => setPlanProtocol(e.target.value)}
                    placeholder="Ex.: PROC-2026/045"
                    className="w-full px-3.5 py-2.5 border border-slate-200 rounded-xl text-sm font-semibold text-slate-900"
                  />
                </div>
                <div>
                  <label className="block text-xs font-bold text-slate-700 mb-1">Status Inicial</label>
                  <select
                    value={planStatus}
                    onChange={e => setPlanStatus(e.target.value as PurchasePlanStatus)}
                    className="w-full px-3.5 py-2.5 border border-slate-200 rounded-xl text-sm font-bold text-slate-900 bg-white"
                  >
                    {PLAN_STATUS_OPTIONS.map(st => (
                      <option key={st} value={st}>{st}</option>
                    ))}
                  </select>
                </div>
              </div>

              <div>
                <label className="block text-xs font-bold text-slate-700 mb-1">Observações Gerais</label>
                <textarea
                  rows={3}
                  value={planObservations}
                  onChange={e => setPlanObservations(e.target.value)}
                  placeholder="Justificativas, prioridade de entrega ou notas para o setor de compras..."
                  className="w-full px-3.5 py-2.5 border border-slate-200 rounded-xl text-sm text-slate-800"
                />
              </div>

              <div className="flex justify-end gap-2 pt-2">
                <button
                  type="button"
                  onClick={() => setShowSaveModal(false)}
                  className="px-4 py-2.5 bg-slate-100 text-slate-700 rounded-xl text-xs font-bold hover:bg-slate-200"
                >
                  Cancelar
                </button>
                <button
                  type="submit"
                  disabled={isSavingPlan}
                  className="px-5 py-2.5 bg-blue-600 text-white rounded-xl text-xs font-bold hover:bg-blue-700 disabled:opacity-60"
                >
                  {isSavingPlan ? 'Salvando...' : 'Confirmar e Salvar'}
                </button>
              </div>
            </form>
          </div>
        </div>
      )}

      {/* ==================== MODAL: OCULTAR ITEM ==================== */}
      {hideModalTarget && (
        <div className="fixed inset-0 bg-black/45 backdrop-blur-sm z-[100] flex items-center justify-center p-4">
          <div className="bg-white w-full max-w-md rounded-3xl p-6 shadow-2xl border border-slate-200 space-y-4">
            <div className="flex items-center justify-between">
              <h3 className="text-base font-extrabold text-slate-900">Ocultar Material do Planejamento</h3>
              <button
                type="button"
                onClick={() => setHideModalTarget(null)}
                className="p-1.5 text-slate-400 hover:text-slate-700 rounded-full hover:bg-slate-100"
              >
                <X size={18} />
              </button>
            </div>
            <p className="text-xs text-slate-600">
              O item <strong className="text-slate-900">{hideModalTarget.name}</strong> será movido para a aba{' '}
              <strong>Itens Ocultos / Descontinuados</strong> e poderá ser restaurado a qualquer momento.
            </p>
            <div>
              <label className="block text-xs font-bold text-slate-700 mb-1">Motivo</label>
              <input
                type="text"
                value={hideReason}
                onChange={e => setHideReason(e.target.value)}
                placeholder="Ex.: Descontinuado, substituído, compra eventual..."
                className="w-full px-3.5 py-2 border border-slate-200 rounded-xl text-xs font-semibold text-slate-900"
              />
            </div>
            <div className="flex justify-end gap-2 pt-1">
              <button
                type="button"
                onClick={() => setHideModalTarget(null)}
                className="px-4 py-2 bg-slate-100 text-slate-700 rounded-xl text-xs font-bold hover:bg-slate-200"
              >
                Cancelar
              </button>
              <button
                type="button"
                onClick={async () => {
                  const target = hideModalTarget;
                  setHideModalTarget(null);
                  await onHideMaterial({ ...target, reason: hideReason.trim() });
                }}
                className="px-4 py-2 bg-slate-900 text-white rounded-xl text-xs font-bold hover:bg-slate-800"
              >
                Ocultar Item
              </button>
            </div>
          </div>
        </div>
      )}

      {/* ==================== MODAL: EXCLUIR PLANO ==================== */}
      {confirmDeletePlanId && (
        <div className="fixed inset-0 bg-black/45 backdrop-blur-sm z-[100] flex items-center justify-center p-4">
          <div className="bg-white w-full max-w-sm rounded-3xl p-6 shadow-2xl border border-slate-200 space-y-4">
            <h3 className="text-base font-extrabold text-slate-900">Excluir Plano Salvo?</h3>
            <p className="text-xs text-slate-600">
              Esta ação remove permanentemente o histórico deste plano de compras do banco de dados.
            </p>
            <div className="flex justify-end gap-2">
              <button
                type="button"
                onClick={() => setConfirmDeletePlanId(null)}
                className="px-4 py-2 bg-slate-100 text-slate-700 rounded-xl text-xs font-bold hover:bg-slate-200"
              >
                Cancelar
              </button>
              <button
                type="button"
                onClick={async () => {
                  const id = confirmDeletePlanId;
                  setConfirmDeletePlanId(null);
                  await onDeletePlan(id);
                }}
                className="px-4 py-2 bg-rose-600 text-white rounded-xl text-xs font-bold hover:bg-rose-700"
              >
                Sim, Excluir
              </button>
            </div>
          </div>
        </div>
      )}
    </div>
  );
};
