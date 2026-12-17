import React, { useMemo, useState } from 'react';
import {
  Package,
  Users,
  Plus,
  ArrowUpRight,
  ChevronRight,
  Search,
  X,
  Download,
  FileText,
  Scale,
  Trash2,
  Edit2,
  Check,
  History,
  AlertTriangle,
  SlidersHorizontal,
  Tag,
  Printer,
  Calendar
} from 'lucide-react';
import { format, addDays, subDays, startOfDay, endOfDay, differenceInCalendarDays, parseISO, isValid as isValidDate } from 'date-fns';
import { ptBR } from 'date-fns/locale';
import * as XLSX from 'xlsx';
import { jsPDF } from 'jspdf';
import autoTable from 'jspdf-autotable';
import { Item, Transaction } from '../types';

export interface ConsolidatedMaterial {
  key: string;
  code: string;
  name: string;
  unit_measure: string;
  category: string;
  supplier: string;
  origin: 'contract' | 'extra' | 'donation';
  unit_price: number;
  total_quantity: number;
  min_quantity: number;
  batches: Item[];
  consumption90d: number;
  weeklyRate90d: number;
  durationWeeks: number | 'infinite';
  predictedEndDate: Date | null;
  predictedEndLabel: string;
  monthGroupKey: string;
  monthGroupLabel: string;
  situation: 'zero' | 'low' | 'normal';
  hasExpiring60d: boolean;
  hasExpiredWithStock: boolean;
  soonestExpiryDays: number | null;
}

interface InventoryViewProps {
  items: Item[];
  transactions: Transaction[];
  categories: string[];
  inventoryLocation: 'Almoxarifado' | 'Farmácia';
  onLocationChange: (loc: 'Almoxarifado' | 'Farmácia') => void;
  hasFullView: boolean;
  isAlmoxarifado: boolean;
  isDirector: boolean;
  canMutateStock: boolean;
  letterheadImage: string | null;
  onRequestFromAlmoxarifado: () => void;
  onOpenNewEntryForMaterial: (material: {
    name: string;
    category: string | null;
    supplier: string | null;
    unit_measure?: string | null;
    origin: 'contract' | 'extra' | 'donation';
    unit_price: number;
    min_quantity: number;
    medication_type?: string;
  }) => void;
  onOpenBatchEntry: (item: Item) => void;
  onOpenBatchExit: (item: Item) => void;
  onOpenManageCategories: () => void;
  onExportLowStockPDF: () => void;
  onUpdateMaterialName: (batchIds: string[], oldNames: string[], newName: string) => Promise<void>;
  onUpdateMaterialCategory: (batchIds: string[], newCategory: string) => Promise<void>;
  onUpdateBatchPrice: (item: Item, newPrice: number) => Promise<void>;
  onUpdateBatchQuantity: (item: Item, newQuantity: number) => Promise<void>;
  onSoftDeleteBatches: (batchIds: string[]) => Promise<void>;
  onApplyBalanceAdjustments: (adjustments: { item: Item; newQty: number }[]) => Promise<void>;
  showToast: (message: string, type?: 'success' | 'error' | 'info') => void;
}

type QuickFilter = 'all' | 'zero' | 'low' | 'expiring';
type SortOption = 'name_asc' | 'name_desc' | 'duration_asc' | 'duration_desc';
type DensityMode = 'comfortable' | 'compact';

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

const isConsumptionExit90d = (t: Transaction): boolean => {
  if (t.deletedAt || t.type !== 'exit' || t.isReturn) return false;
  const excludedReasons = new Set(['doacao', 'vencido', 'perda', 'troca', 'permuta', 'ajuste', 'devolucao']);
  if (t.exitReason && excludedReasons.has(t.exitReason)) return false;

  const meta = normalizeText(`${t.sector || ''} ${t.observation || ''} ${t.expiryReason || ''}`);
  const forbidden = ['devoluc', 'doac', 'troca', 'permuta', 'vencid', 'descarte', 'perda', 'avaria', 'ajuste', 'balanc', 'inventar'];
  if (forbidden.some(kw => meta.includes(kw))) return false;
  return t.exitReason === 'consumo' || !t.exitReason;
};

const formatCurrency = (val: number): string =>
  val.toLocaleString('pt-BR', { style: 'currency', currency: 'BRL' });

const formatNumber = (val: number, decimals = 0): string =>
  val.toLocaleString('pt-BR', { minimumFractionDigits: decimals, maximumFractionDigits: decimals });

const capitalizeFirst = (s: string): string => (s ? s.charAt(0).toUpperCase() + s.slice(1) : s);

const extractShortUnit = (unitMeasure?: string | null): string => {
  if (!unitMeasure) return 'UN';
  const match = unitMeasure.match(/\(([^)]+)\)/);
  if (match && match[1]) return match[1].trim().toUpperCase();
  return unitMeasure.trim().toUpperCase();
};

export const InventoryView: React.FC<InventoryViewProps> = ({
  items,
  transactions,
  categories,
  inventoryLocation,
  onLocationChange,
  hasFullView,
  isAlmoxarifado,
  isDirector,
  canMutateStock,
  letterheadImage,
  onRequestFromAlmoxarifado,
  onOpenNewEntryForMaterial,
  onOpenBatchEntry,
  onOpenBatchExit,
  onOpenManageCategories,
  onExportLowStockPDF,
  onUpdateMaterialName,
  onUpdateMaterialCategory,
  onUpdateBatchPrice,
  onUpdateBatchQuantity,
  onSoftDeleteBatches,
  onApplyBalanceAdjustments,
  showToast
}) => {
  // Filters, sorting & density
  const [quickFilter, setQuickFilter] = useState<QuickFilter>('all');
  const [searchTerm, setSearchTerm] = useState('');
  const [categoryFilter, setCategoryFilter] = useState('all');
  const [sortBy, setSortBy] = useState<SortOption>('name_asc');
  const [density, setDensity] = useState<DensityMode>('comfortable');

  // Expanded material rows
  const [expandedKeys, setExpandedKeys] = useState<Set<string>>(new Set());

  // Inline edits (Material Name, Category, Batch Price, Batch Qty)
  const [editingName, setEditingName] = useState<{ key: string; batchIds: string[]; oldNames: string[]; value: string; category: string } | null>(null);
  const [editingCategory, setEditingCategory] = useState<{ key: string; batchIds: string[]; value: string; customValue: string } | null>(null);
  const [editingBatchPrice, setEditingBatchPrice] = useState<{ id: string; price: number } | null>(null);
  const [editingBatchQty, setEditingBatchQty] = useState<{ id: string; quantity: number } | null>(null);

  // Inline delete confirmations (material & batch)
  const [confirmDeleteMaterialKey, setConfirmDeleteMaterialKey] = useState<string | null>(null);
  const [confirmDeleteBatchId, setConfirmDeleteBatchId] = useState<string | null>(null);
  const [isProcessingDelete, setIsProcessingDelete] = useState(false);

  // Bulk delete mode for zero-stock items
  const [bulkDeleteMode, setBulkDeleteMode] = useState(false);
  const [selectedZeroKeys, setSelectedZeroKeys] = useState<Set<string>>(new Set());

  // Batch exit history modal
  const [batchHistoryTarget, setBatchHistoryTarget] = useState<Item | null>(null);

  // Balanço de Estoque modal
  const [showBalanceModal, setShowBalanceModal] = useState(false);
  const [balanceSearch, setBalanceSearch] = useState('');
  const [balanceCounts, setBalanceCounts] = useState<Record<string, string>>({});
  const [isSavingBalance, setIsSavingBalance] = useState(false);

  const today = useMemo(() => new Date(), []);

  // Consolidate all active items (INCLUDING quantity === 0) by code or normalized name
  const consolidatedMaterials = useMemo<ConsolidatedMaterial[]>(() => {
    const todayStart = startOfDay(today);
    const todayEnd = endOfDay(today);
    const window90Start = startOfDay(subDays(today, 90));

    const locationItems = items.filter(
      i => !i.deletedAt && (i.location || 'Almoxarifado') === inventoryLocation
    );

    interface Bucket {
      key: string;
      code: string;
      name: string;
      unit_measure: string;
      category: string;
      supplier: string;
      origin: 'contract' | 'extra' | 'donation';
      unit_price: number;
      total_quantity: number;
      stored_min_quantity: number;
      batches: Item[];
      consumption90d: number;
      hasExpiring60d: boolean;
      hasExpiredWithStock: boolean;
      soonestExpiryDays: number | null;
    }

    const buckets = new Map<string, Bucket>();
    const itemIdToKey = new Map<string, string>();
    const nameToKey = new Map<string, string>();

    locationItems.forEach(item => {
      const rawCode = ((item as Item & { code?: string }).code || '').trim();
      const normName = normalizeText(item.name);
      const key = rawCode
        ? `code:${normalizeText(rawCode)}`
        : (nameToKey.get(normName) || `name:${normName}`);

      if (!buckets.has(key)) {
        buckets.set(key, {
          key,
          code: rawCode,
          name: item.name.trim(),
          unit_measure: item.unit_measure?.trim() || 'Unidade (UN)',
          category: item.category || 'Outros',
          supplier: item.supplier || 'Não informado',
          origin: item.origin || 'extra',
          unit_price: 0,
          total_quantity: 0,
          stored_min_quantity: Number(item.min_quantity) || 0,
          batches: [],
          consumption90d: 0,
          hasExpiring60d: false,
          hasExpiredWithStock: false,
          soonestExpiryDays: null
        });
      }

      if (normName && !nameToKey.has(normName)) {
        nameToKey.set(normName, key);
      }
      if (item.id) {
        itemIdToKey.set(item.id, key);
      }

      const b = buckets.get(key)!;
      b.batches.push(item);

      const qty = Number(item.quantity) || 0;
      b.total_quantity += qty;

      if (!b.code && rawCode) b.code = rawCode;
      if (item.unit_measure?.trim()) b.unit_measure = item.unit_measure.trim();
      if (item.category && b.category === 'Outros') b.category = item.category;
      if (item.supplier && b.supplier === 'Não informado') b.supplier = item.supplier;
      if ((Number(item.min_quantity) || 0) > b.stored_min_quantity) {
        b.stored_min_quantity = Number(item.min_quantity) || 0;
      }

      if (qty > 0) {
        const exp = parseSafeDate(item.expiry_date);
        if (exp) {
          const diffDays = differenceInCalendarDays(startOfDay(exp), todayStart);
          if (diffDays < 0) {
            b.hasExpiredWithStock = true;
            b.hasExpiring60d = true;
          } else if (diffDays <= 60) {
            b.hasExpiring60d = true;
          }
          if (b.soonestExpiryDays === null || diffDays < b.soonestExpiryDays) {
            b.soonestExpiryDays = diffDays;
          }
        }
      }
    });

    // 90-day consumption aggregation
    transactions.forEach(t => {
      if ((t.location || 'Almoxarifado') !== inventoryLocation) return;
      if (!isConsumptionExit90d(t)) return;
      const tDate = parseSafeDate(t.date) || new Date(t.date);
      if (!isValidDate(tDate)) return;
      const tMs = tDate.getTime();
      if (tMs < window90Start.getTime() || tMs > todayEnd.getTime()) return;

      const resolvedKey = itemIdToKey.get(t.item_id) || nameToKey.get(normalizeText(t.item_name));
      if (!resolvedKey) return;
      const bucket = buckets.get(resolvedKey);
      if (!bucket) return;

      const qty = Number(t.quantity) || 0;
      if (qty > 0) {
        bucket.consumption90d += qty;
      }
    });

    const result: ConsolidatedMaterial[] = [];

    buckets.forEach(b => {
      // Latest non-zero unit price across batches
      const sortedBatchesForRecency = [...b.batches].sort((a, c) => {
        const da = new Date((a as unknown as { createdAt?: string }).createdAt || 0).getTime();
        const dc = new Date((c as unknown as { createdAt?: string }).createdAt || 0).getTime();
        return dc - da;
      });
      const batchWithPrice = sortedBatchesForRecency.find(x => (Number(x.unit_price) || 0) > 0);
      const latestPrice = batchWithPrice
        ? Number(batchWithPrice.unit_price)
        : (Number(sortedBatchesForRecency[0]?.unit_price) || 0);

      const newestCat = sortedBatchesForRecency.find(x => x.category)?.category;
      const newestSup = sortedBatchesForRecency.find(x => x.supplier)?.supplier;
      const newestUnit = sortedBatchesForRecency.find(x => x.unit_measure?.trim())?.unit_measure?.trim();

      // Order batches inside expansion: stock > 0 first (FEFO), then zero stock
      const orderedBatches = [...b.batches].sort((a, c) => {
        const aHas = (Number(a.quantity) || 0) > 0 ? 0 : 1;
        const cHas = (Number(c.quantity) || 0) > 0 ? 0 : 1;
        if (aHas !== cHas) return aHas - cHas;
        const expA = parseSafeDate(a.expiry_date);
        const expC = parseSafeDate(c.expiry_date);
        if (!expA && !expC) return 0;
        if (!expA) return 1;
        if (!expC) return -1;
        return expA.getTime() - expC.getTime();
      });

      const weeklyRate90d = (b.consumption90d * 7) / 90;
      const computedMin = weeklyRate90d > 0
        ? Math.max(b.stored_min_quantity, Math.ceil(weeklyRate90d * 5))
        : b.stored_min_quantity;

      let durationWeeks: number | 'infinite' = 'infinite';
      let predictedEndDate: Date | null = null;
      let predictedEndLabel = 'Sem consumo (90d)';
      let monthGroupKey = '9999-99-infinite';
      let monthGroupLabel = 'Sem previsão de término (Consumo zero)';

      if (b.total_quantity <= 0) {
        durationWeeks = weeklyRate90d > 0 ? 0 : 'infinite';
        predictedEndLabel = weeklyRate90d > 0 ? 'Esgotado' : 'Sem consumo (90d)';
        monthGroupKey = '0000-00-zero';
        monthGroupLabel = 'Sem estoque / Ruptura (Zerados)';
      } else if (weeklyRate90d > 0) {
        durationWeeks = b.total_quantity / weeklyRate90d;
        const daysRemaining = Math.min(3650, Math.max(0, Math.round(durationWeeks * 7)));
        predictedEndDate = addDays(todayStart, daysRemaining);
        const shortMonth = capitalizeFirst(format(predictedEndDate, 'MMM/yyyy', { locale: ptBR }).replace('.', ''));
        predictedEndLabel = `Até ${shortMonth}`;
        monthGroupKey = format(predictedEndDate, 'yyyy-MM');
        monthGroupLabel = `Previsão de término: ${capitalizeFirst(format(predictedEndDate, "MMMM 'de' yyyy", { locale: ptBR }))}`;
      }

      let situation: 'zero' | 'low' | 'normal' = 'normal';
      if (b.total_quantity <= 0) {
        situation = 'zero';
      } else if (computedMin > 0 && b.total_quantity <= computedMin) {
        situation = 'low';
      }

      result.push({
        key: b.key,
        code: b.code,
        name: b.name,
        unit_measure: newestUnit || b.unit_measure,
        category: newestCat || b.category,
        supplier: newestSup || b.supplier,
        origin: sortedBatchesForRecency[0]?.origin || b.origin,
        unit_price: latestPrice,
        total_quantity: b.total_quantity,
        min_quantity: computedMin,
        batches: orderedBatches,
        consumption90d: b.consumption90d,
        weeklyRate90d,
        durationWeeks,
        predictedEndDate,
        predictedEndLabel,
        monthGroupKey,
        monthGroupLabel,
        situation,
        hasExpiring60d: b.hasExpiring60d,
        hasExpiredWithStock: b.hasExpiredWithStock,
        soonestExpiryDays: b.soonestExpiryDays
      });
    });

    return result;
  }, [items, transactions, inventoryLocation, today]);

  // Summary card counts (always across all active materials of this location)
  const summaryCounts = useMemo(() => {
    const totalMaterials = consolidatedMaterials.length;
    const totalUnits = consolidatedMaterials.reduce((s, m) => s + Math.max(0, m.total_quantity), 0);
    const zeroCount = consolidatedMaterials.filter(m => m.total_quantity <= 0).length;
    const lowCount = consolidatedMaterials.filter(m => m.situation === 'low').length;
    const expiringCount = consolidatedMaterials.filter(m => m.hasExpiring60d).length;
    return { totalMaterials, totalUnits, zeroCount, lowCount, expiringCount };
  }, [consolidatedMaterials]);

  const availableCategories = useMemo(() => {
    const set = new Set<string>(categories);
    consolidatedMaterials.forEach(m => {
      if (m.category) set.add(m.category);
    });
    return Array.from(set).sort((a, b) => a.localeCompare(b));
  }, [categories, consolidatedMaterials]);

  // Filtered & sorted rows
  const filteredMaterials = useMemo(() => {
    const q = normalizeText(searchTerm);
    const list = consolidatedMaterials.filter(m => {
      if (quickFilter === 'zero' && m.total_quantity > 0) return false;
      if (quickFilter === 'low' && m.situation !== 'low') return false;
      if (quickFilter === 'expiring' && !m.hasExpiring60d) return false;
      if (categoryFilter !== 'all' && m.category !== categoryFilter) return false;

      if (q) {
        const batchMatch = m.batches.some(
          b => normalizeText(b.batch_number).includes(q) || normalizeText(b.supplier).includes(q)
        );
        const hay = normalizeText(`${m.name} ${m.code} ${m.category} ${m.supplier}`);
        if (!hay.includes(q) && !batchMatch) return false;
      }
      return true;
    });

    return [...list].sort((a, b) => {
      if (sortBy === 'name_asc') return a.name.localeCompare(b.name);
      if (sortBy === 'name_desc') return b.name.localeCompare(a.name);

      const durA = a.total_quantity <= 0 ? -1 : (a.durationWeeks === 'infinite' ? Number.MAX_SAFE_INTEGER : a.durationWeeks);
      const durB = b.total_quantity <= 0 ? -1 : (b.durationWeeks === 'infinite' ? Number.MAX_SAFE_INTEGER : b.durationWeeks);

      if (sortBy === 'duration_asc') {
        if (durA !== durB) return durA - durB;
        return a.name.localeCompare(b.name);
      }
      if (durA !== durB) return durB - durA;
      return a.name.localeCompare(b.name);
    });
  }, [consolidatedMaterials, quickFilter, categoryFilter, searchTerm, sortBy]);

  // Visual month dividers when sorting by duration_asc
  const displayRowsWithDividers = useMemo(() => {
    if (sortBy !== 'duration_asc') {
      return filteredMaterials.map(m => ({ type: 'row' as const, material: m }));
    }
    const entries: Array<
      | { type: 'divider'; key: string; label: string; count: number }
      | { type: 'row'; material: ConsolidatedMaterial }
    > = [];
    let currentKey = '';
    const groupCounts: Record<string, number> = {};
    filteredMaterials.forEach(m => {
      groupCounts[m.monthGroupKey] = (groupCounts[m.monthGroupKey] || 0) + 1;
    });
    filteredMaterials.forEach(m => {
      if (m.monthGroupKey !== currentKey) {
        currentKey = m.monthGroupKey;
        entries.push({
          type: 'divider',
          key: `div-${currentKey}`,
          label: m.monthGroupLabel,
          count: groupCounts[currentKey] || 0
        });
      }
      entries.push({ type: 'row', material: m });
    });
    return entries;
  }, [filteredMaterials, sortBy]);

  const toggleExpand = (key: string) => {
    setExpandedKeys(prev => {
      const next = new Set(prev);
      if (next.has(key)) next.delete(key);
      else next.add(key);
      return next;
    });
  };

  // Zero-stock materials visible for bulk delete mode
  const zeroMaterials = useMemo(
    () => filteredMaterials.filter(m => m.total_quantity <= 0),
    [filteredMaterials]
  );

  const toggleBulkZeroMode = () => {
    if (bulkDeleteMode) {
      setBulkDeleteMode(false);
      setSelectedZeroKeys(new Set());
    } else {
      setBulkDeleteMode(true);
      setQuickFilter('zero');
      setSelectedZeroKeys(new Set());
    }
  };

  const handleBulkDeleteConfirmed = async () => {
    if (!isAlmoxarifado || selectedZeroKeys.size === 0) return;
    setIsProcessingDelete(true);
    try {
      const ids: string[] = [];
      consolidatedMaterials.forEach(m => {
        if (selectedZeroKeys.has(m.key) && m.total_quantity <= 0) {
          m.batches.forEach(b => {
            if (b.id) ids.push(b.id);
          });
        }
      });
      if (ids.length > 0) {
        await onSoftDeleteBatches(ids);
      }
      setBulkDeleteMode(false);
      setSelectedZeroKeys(new Set());
      if (quickFilter === 'zero') setQuickFilter('all');
    } finally {
      setIsProcessingDelete(false);
    }
  };

  const handleConfirmDirectDeleteMaterial = async (m: ConsolidatedMaterial) => {
    if (!isAlmoxarifado || m.total_quantity > 0) return;
    setIsProcessingDelete(true);
    try {
      const ids = m.batches.map(b => b.id).filter(Boolean);
      if (ids.length > 0) {
        await onSoftDeleteBatches(ids);
      }
      setConfirmDeleteMaterialKey(null);
    } finally {
      setIsProcessingDelete(false);
    }
  };

  const handleConfirmDeleteBatch = async (batch: Item) => {
    if (!isAlmoxarifado) return;
    setIsProcessingDelete(true);
    try {
      await onSoftDeleteBatches([batch.id]);
      setConfirmDeleteBatchId(null);
    } finally {
      setIsProcessingDelete(false);
    }
  };

  // Exports
  const handleExportExcel = () => {
    try {
      const data = filteredMaterials.map(m => ({
        'Código': m.code || '---',
        'Material / Insumo': m.name,
        'Unidade': extractShortUnit(m.unit_measure),
        'Categoria': m.category,
        'Fornecedor': m.supplier,
        ...(hasFullView ? { 'Preço Unitário (R$)': m.unit_price } : {}),
        'Saldo Total': m.total_quantity,
        'Estoque Mínimo': m.min_quantity,
        'Qtd. Lotes': m.batches.length,
        'Consumo 90d': m.consumption90d,
        'Duração (Semanas)': m.durationWeeks === 'infinite' ? '∞' : m.durationWeeks.toFixed(1),
        'Previsão Término': m.predictedEndLabel,
        'Situação': m.situation === 'zero' ? 'Zerado' : m.situation === 'low' ? 'Estoque Baixo' : 'Normal',
        'Validade Próxima (60d)': m.hasExpiring60d ? 'Sim' : 'Não'
      }));

      const ws = XLSX.utils.json_to_sheet(data);
      const wb = XLSX.utils.book_new();
      XLSX.utils.book_append_sheet(wb, ws, 'Estoque Consolidado');
      XLSX.writeFile(wb, `Estoque_${inventoryLocation}_${format(new Date(), 'dd-MM-yyyy')}.xlsx`);
      showToast('Planilha de estoque exportada com sucesso!', 'success');
    } catch (error) {
      console.error('Erro ao exportar Excel:', error);
      showToast('Erro ao gerar planilha Excel.', 'error');
    }
  };

  const handleExportPDF = () => {
    try {
      const doc = new jsPDF({ orientation: 'landscape' });
      let startY = 16;

      if (letterheadImage) {
        try {
          doc.addImage(letterheadImage, 'PNG', 14, 10, 269, 24);
          startY = 40;
        } catch {
          startY = 16;
        }
      }

      doc.setFontSize(15);
      doc.setFont('helvetica', 'bold');
      doc.setTextColor(15, 23, 42);
      doc.text(`Posição Consolidada de Estoque — ${inventoryLocation}`, 14, startY);
      startY += 6;

      doc.setFontSize(9);
      doc.setFont('helvetica', 'normal');
      doc.setTextColor(71, 85, 105);
      doc.text(
        `Gerado em ${format(new Date(), 'dd/MM/yyyy HH:mm')}  ·  ${filteredMaterials.length} materiais exibidos  ·  ${formatNumber(summaryCounts.totalUnits)} unidades totais  ·  ${summaryCounts.zeroCount} zerados`,
        14,
        startY
      );
      startY += 6;

      const head = hasFullView
        ? [['Material / Insumo', 'Unid.', 'Categoria', 'Fornecedor', 'Preço Un.', 'Saldo', 'Mín.', 'Lotes', 'Duração (90d)', 'Previsão', 'Situação']]
        : [['Material / Insumo', 'Unid.', 'Categoria', 'Saldo', 'Mín.', 'Lotes', 'Duração (90d)', 'Previsão', 'Situação']];

      const body = filteredMaterials.map(m => {
        const statusText =
          m.situation === 'zero'
            ? 'Zerado'
            : m.situation === 'low'
              ? 'Estoque Baixo'
              : 'Normal';
        const durText = m.durationWeeks === 'infinite' ? '∞' : `${m.durationWeeks.toFixed(1)} sem`;

        if (hasFullView) {
          return [
            m.name,
            extractShortUnit(m.unit_measure),
            m.category,
            m.supplier,
            formatCurrency(m.unit_price),
            formatNumber(m.total_quantity),
            formatNumber(m.min_quantity),
            String(m.batches.length),
            durText,
            m.predictedEndLabel,
            m.hasExpiring60d ? `${statusText} (Val. Próx.)` : statusText
          ];
        }
        return [
          m.name,
          extractShortUnit(m.unit_measure),
          m.category,
          formatNumber(m.total_quantity),
          formatNumber(m.min_quantity),
          String(m.batches.length),
          durText,
          m.predictedEndLabel,
          m.hasExpiring60d ? `${statusText} (Val. Próx.)` : statusText
        ];
      });

      autoTable(doc, {
        startY,
        head,
        body,
        theme: 'grid',
        styles: { fontSize: 7.5, cellPadding: 2.2 },
        headStyles: { fillColor: [15, 23, 42], textColor: [255, 255, 255], fontStyle: 'bold' }
      });

      doc.save(`Estoque_${inventoryLocation}_${format(new Date(), 'dd-MM-yyyy')}.pdf`);
      showToast('PDF de estoque exportado com sucesso!', 'success');
    } catch (error) {
      console.error('Erro ao exportar PDF:', error);
      showToast('Erro ao gerar PDF de estoque.', 'error');
    }
  };

  // Balanço de Estoque helpers
  const balanceBatches = useMemo(() => {
    const q = normalizeText(balanceSearch);
    return items
      .filter(i => !i.deletedAt && (i.location || 'Almoxarifado') === inventoryLocation)
      .filter(i => {
        if (!q) return true;
        return (
          normalizeText(i.name).includes(q) ||
          normalizeText(i.batch_number).includes(q) ||
          normalizeText(i.category).includes(q)
        );
      })
      .sort((a, b) => a.name.localeCompare(b.name));
  }, [items, inventoryLocation, balanceSearch]);

  const pendingBalanceAdjustments = useMemo(() => {
    const list: { item: Item; newQty: number }[] = [];
    balanceBatches.forEach(item => {
      const raw = balanceCounts[item.id];
      if (raw !== undefined && raw.trim() !== '') {
        const parsed = Math.max(0, Math.floor(Number(raw)));
        if (!isNaN(parsed) && parsed !== (Number(item.quantity) || 0)) {
          list.push({ item, newQty: parsed });
        }
      }
    });
    return list;
  }, [balanceBatches, balanceCounts]);

  const handlePrintBalanceSheetPDF = () => {
    try {
      const doc = new jsPDF();
      let startY = 16;
      if (letterheadImage) {
        try {
          doc.addImage(letterheadImage, 'PNG', 14, 10, 182, 22);
          startY = 38;
        } catch {
          startY = 16;
        }
      }
      doc.setFontSize(14);
      doc.setFont('helvetica', 'bold');
      doc.text(`Ficha de Balanço Físico — ${inventoryLocation}`, 14, startY);
      doc.setFontSize(9);
      doc.setFont('helvetica', 'normal');
      doc.text(`Data de referência: ${format(new Date(), 'dd/MM/yyyy HH:mm')}  ·  ${balanceBatches.length} lotes listados`, 14, startY + 6);

      autoTable(doc, {
        startY: startY + 12,
        head: [['Material', 'Lote', 'Validade', 'Saldo Sistema', 'Contagem Física']],
        body: balanceBatches.map(b => [
          b.name,
          b.batch_number || 'Sem lote',
          b.expiry_date === 'Indeterminada'
            ? 'Indeterminada'
            : b.expiry_date
              ? format(parseSafeDate(b.expiry_date) || new Date(b.expiry_date), 'dd/MM/yyyy')
              : 'N/A',
          String(b.quantity),
          '_____________'
        ]),
        theme: 'grid',
        styles: { fontSize: 8, cellPadding: 2.5 },
        headStyles: { fillColor: [15, 23, 42] }
      });

      doc.save(`Ficha_Balanco_${inventoryLocation}_${format(new Date(), 'dd-MM-yyyy')}.pdf`);
      showToast('Ficha de conferência para balanço gerada!', 'success');
    } catch (error) {
      console.error('Erro ao imprimir ficha de balanço:', error);
      showToast('Erro ao gerar ficha de balanço.', 'error');
    }
  };

  // Batch exit history list
  const batchExitTransactions = useMemo(() => {
    if (!batchHistoryTarget) return [];
    const targetName = normalizeText(batchHistoryTarget.name);
    const targetBatch = normalizeText(batchHistoryTarget.batch_number);
    return transactions
      .filter(t => {
        if (t.deletedAt || t.type !== 'exit') return false;
        if (t.item_id === batchHistoryTarget.id) return true;
        if (normalizeText(t.item_name) === targetName && targetBatch && normalizeText(t.batch_number) === targetBatch) {
          return true;
        }
        return false;
      })
      .sort((a, b) => new Date(b.date).getTime() - new Date(a.date).getTime());
  }, [batchHistoryTarget, transactions]);

  const cellPadY = density === 'compact' ? 'py-2' : 'py-3.5';

  return (
    <div className="w-full space-y-4">
      {/* Location Header Bar */}
      <div className="w-full flex flex-col sm:flex-row justify-between items-start sm:items-center gap-3 bg-white p-4 rounded-3xl border border-slate-200">
        {hasFullView ? (
          <div className="flex items-center gap-1.5 bg-slate-100 p-1 rounded-2xl border border-slate-200/80">
            <button
              type="button"
              onClick={() => onLocationChange('Almoxarifado')}
              className={`px-4 py-2 rounded-xl text-xs font-bold transition-colors flex items-center gap-2 whitespace-nowrap ${
                inventoryLocation === 'Almoxarifado'
                  ? 'bg-white text-slate-900 shadow-sm'
                  : 'text-slate-600 hover:text-slate-900'
              }`}
            >
              <Package size={15} /> Almoxarifado Geral
            </button>
            <button
              type="button"
              onClick={() => onLocationChange('Farmácia')}
              className={`px-4 py-2 rounded-xl text-xs font-bold transition-colors flex items-center gap-2 whitespace-nowrap ${
                inventoryLocation === 'Farmácia'
                  ? 'bg-white text-slate-900 shadow-sm'
                  : 'text-slate-600 hover:text-slate-900'
              }`}
            >
              <Users size={15} /> Estoque Farmácia
            </button>
          </div>
        ) : (
          <div className="flex items-center gap-3 px-3 py-1.5">
            <div className="p-2 bg-blue-600 text-white rounded-xl">
              {inventoryLocation === 'Farmácia' ? <Users size={16} /> : <Package size={16} />}
            </div>
            <div>
              <p className="text-xs font-extrabold text-slate-900">
                Estoque: <span className="text-blue-700">{inventoryLocation === 'Farmácia' ? 'Medicamentos (Farmácia)' : 'Almoxarifado Geral'}</span>
              </p>
              <p className="text-[11px] text-slate-500">Visão consolidada de lotes e validades</p>
            </div>
          </div>
        )}

        <div className="flex flex-wrap items-center gap-2">
          {inventoryLocation === 'Farmácia' && !isDirector && (
            <button
              type="button"
              onClick={onRequestFromAlmoxarifado}
              className="px-4 py-2 bg-emerald-600 hover:bg-emerald-700 text-white font-bold text-xs rounded-xl transition-colors flex items-center gap-1.5 whitespace-nowrap"
            >
              <Plus size={15} /> Solicitar ao Almoxarifado
            </button>
          )}
          <span className="text-xs font-semibold text-slate-500">
            Unidade: <strong className="text-slate-900">{inventoryLocation}</strong>
          </span>
        </div>
      </div>

      {/* 4 Clickable Summary & Quick Filter Cards */}
      <div className="w-full grid grid-cols-1 md:grid-cols-2 lg:grid-cols-4 gap-3">
        <button
          type="button"
          onClick={() => setQuickFilter('all')}
          className={`text-left bg-white rounded-2xl border p-4 transition-all cursor-pointer ${
            quickFilter === 'all'
              ? 'border-blue-500 ring-2 ring-blue-500/15'
              : 'border-slate-200 hover:border-slate-300'
          }`}
        >
          <p className="text-xs font-semibold text-slate-500">Total de Materiais</p>
          <div className="flex items-baseline justify-between gap-2 mt-1">
            <span className="text-2xl font-extrabold text-slate-900 tabular-nums">
              {formatNumber(summaryCounts.totalMaterials)}
            </span>
            <span className="text-xs font-semibold text-slate-500 tabular-nums">
              {formatNumber(summaryCounts.totalUnits)} un. em estoque
            </span>
          </div>
          <p className="text-[11px] text-blue-700 font-semibold mt-1.5">
            {quickFilter === 'all' ? 'Exibindo todos os materiais' : 'Clique para mostrar todos'}
          </p>
        </button>

        <button
          type="button"
          onClick={() => setQuickFilter(prev => (prev === 'zero' ? 'all' : 'zero'))}
          className={`text-left bg-white rounded-2xl border p-4 transition-all cursor-pointer ${
            quickFilter === 'zero'
              ? 'border-rose-500 ring-2 ring-rose-500/15 bg-rose-50/30'
              : 'border-slate-200 hover:border-rose-300'
          }`}
        >
          <p className="text-xs font-semibold text-slate-500">Zerados / Ruptura</p>
          <div className="flex items-baseline justify-between gap-2 mt-1">
            <span className="text-2xl font-extrabold text-rose-700 tabular-nums">
              {formatNumber(summaryCounts.zeroCount)}
            </span>
            <span className="text-[11px] font-semibold text-rose-600">Saldo &le; 0</span>
          </div>
          <p className="text-[11px] text-slate-500 mt-1.5">
            {quickFilter === 'zero' ? 'Filtro ativo · clique para limpar' : 'Filtrar itens sem saldo'}
          </p>
        </button>

        <button
          type="button"
          onClick={() => setQuickFilter(prev => (prev === 'low' ? 'all' : 'low'))}
          className={`text-left bg-white rounded-2xl border p-4 transition-all cursor-pointer ${
            quickFilter === 'low'
              ? 'border-amber-500 ring-2 ring-amber-500/15 bg-amber-50/30'
              : 'border-slate-200 hover:border-amber-300'
          }`}
        >
          <p className="text-xs font-semibold text-slate-500">Estoque Baixo</p>
          <div className="flex items-baseline justify-between gap-2 mt-1">
            <span className="text-2xl font-extrabold text-amber-700 tabular-nums">
              {formatNumber(summaryCounts.lowCount)}
            </span>
            <span className="text-[11px] font-semibold text-amber-700">Abaixo do mínimo</span>
          </div>
          <p className="text-[11px] text-slate-500 mt-1.5">
            {quickFilter === 'low' ? 'Filtro ativo · clique para limpar' : 'Filtrar reposição urgente'}
          </p>
        </button>

        <button
          type="button"
          onClick={() => setQuickFilter(prev => (prev === 'expiring' ? 'all' : 'expiring'))}
          className={`text-left bg-white rounded-2xl border p-4 transition-all cursor-pointer ${
            quickFilter === 'expiring'
              ? 'border-purple-500 ring-2 ring-purple-500/15 bg-purple-50/30'
              : 'border-slate-200 hover:border-purple-300'
          }`}
        >
          <p className="text-xs font-semibold text-slate-500">Validade Próxima</p>
          <div className="flex items-baseline justify-between gap-2 mt-1">
            <span className="text-2xl font-extrabold text-purple-700 tabular-nums">
              {formatNumber(summaryCounts.expiringCount)}
            </span>
            <span className="text-[11px] font-semibold text-purple-700">Próx. 60 dias</span>
          </div>
          <p className="text-[11px] text-slate-500 mt-1.5">
            {quickFilter === 'expiring' ? 'Filtro ativo · clique para limpar' : 'Filtrar lotes a vencer'}
          </p>
        </button>
      </div>

      {/* Organized 2-Line Toolbar */}
      <div className="bg-white rounded-3xl border border-slate-200 p-4 space-y-3">
        {/* Line 1: Quick Actions */}
        <div className="flex flex-wrap items-center justify-between gap-2 pb-3 border-b border-slate-100">
          <div className="flex flex-wrap items-center gap-2">
            {hasFullView && (
              <>
                <button
                  type="button"
                  onClick={handleExportExcel}
                  className="px-3.5 py-2 bg-emerald-50 hover:bg-emerald-100 text-emerald-800 border border-emerald-200 rounded-xl text-xs font-bold flex items-center gap-1.5 transition-colors whitespace-nowrap"
                >
                  <Download size={14} /> Exportar Excel (.xlsx)
                </button>
                <button
                  type="button"
                  onClick={handleExportPDF}
                  className="px-3.5 py-2 bg-slate-50 hover:bg-slate-100 text-slate-700 border border-slate-200 rounded-xl text-xs font-bold flex items-center gap-1.5 transition-colors whitespace-nowrap"
                >
                  <FileText size={14} /> Exportar PDF
                </button>
                <button
                  type="button"
                  onClick={onExportLowStockPDF}
                  className="px-3.5 py-2 bg-amber-50 hover:bg-amber-100 text-amber-800 border border-amber-200 rounded-xl text-xs font-bold flex items-center gap-1.5 transition-colors whitespace-nowrap"
                >
                  <Printer size={14} /> Relatório Crítico
                </button>
              </>
            )}
            {isAlmoxarifado && (
              <>
                <button
                  type="button"
                  onClick={() => {
                    setBalanceSearch('');
                    setBalanceCounts({});
                    setShowBalanceModal(true);
                  }}
                  className="px-3.5 py-2 bg-blue-50 hover:bg-blue-100 text-blue-800 border border-blue-200 rounded-xl text-xs font-bold flex items-center gap-1.5 transition-colors whitespace-nowrap"
                >
                  <Scale size={14} /> Balanço de Estoque
                </button>
                <button
                  type="button"
                  onClick={onOpenManageCategories}
                  className="px-3.5 py-2 bg-slate-50 hover:bg-slate-100 text-slate-700 border border-slate-200 rounded-xl text-xs font-bold flex items-center gap-1.5 transition-colors whitespace-nowrap"
                >
                  <Tag size={14} /> Categorias
                </button>
              </>
            )}
          </div>

          <div className="flex items-center gap-2">
            {quickFilter !== 'all' && (
              <button
                type="button"
                onClick={() => setQuickFilter('all')}
                className="px-3 py-1.5 bg-slate-900 hover:bg-slate-800 text-white rounded-xl text-xs font-bold flex items-center gap-1.5 transition-colors whitespace-nowrap"
              >
                <X size={13} /> Mostrar todos
              </button>
            )}
            <span className="text-xs text-slate-500 font-medium tabular-nums">
              {filteredMaterials.length} {filteredMaterials.length === 1 ? 'material' : 'materiais'}
            </span>
          </div>
        </div>

        {/* Line 2: Search, Category, Sort, Density, Bulk Delete Zeroed */}
        <div className="flex flex-wrap items-center gap-2.5">
          {/* Wide Search */}
          <div className="relative flex-1 min-w-[240px]">
            <Search size={15} className="absolute left-3.5 top-1/2 -translate-y-1/2 text-slate-400" />
            <input
              type="text"
              value={searchTerm}
              onChange={e => setSearchTerm(e.target.value)}
              placeholder="Buscar por nome, código, lote ou fornecedor..."
              className="w-full pl-9 pr-9 py-2 bg-slate-50 border border-slate-200 rounded-xl text-xs font-semibold text-slate-800 focus:outline-none focus:ring-2 focus:ring-blue-500/20"
            />
            {searchTerm && (
              <button
                type="button"
                onClick={() => setSearchTerm('')}
                className="absolute right-2.5 top-1/2 -translate-y-1/2 p-1 text-slate-400 hover:text-slate-700 rounded-md"
                title="Limpar busca"
                aria-label="Limpar busca"
              >
                <X size={14} />
              </button>
            )}
          </div>

          {/* Category Filter */}
          <select
            value={categoryFilter}
            onChange={e => setCategoryFilter(e.target.value)}
            className="px-3 py-2 bg-slate-50 border border-slate-200 rounded-xl text-xs font-bold text-slate-700 focus:outline-none focus:ring-2 focus:ring-blue-500/20"
          >
            <option value="all">Todas Categorias</option>
            {availableCategories.map(cat => (
              <option key={cat} value={cat}>{cat}</option>
            ))}
          </select>

          {/* Sort Select */}
          <select
            value={sortBy}
            onChange={e => setSortBy(e.target.value as SortOption)}
            className="px-3 py-2 bg-slate-50 border border-slate-200 rounded-xl text-xs font-bold text-slate-700 focus:outline-none focus:ring-2 focus:ring-blue-500/20"
          >
            <option value="name_asc">Ordem: A–Z</option>
            <option value="name_desc">Ordem: Z–A</option>
            <option value="duration_asc">Duração do Estoque: Menor &rarr; Maior</option>
            <option value="duration_desc">Duração do Estoque: Maior &rarr; Menor</option>
          </select>

          {/* Visual Density Toggle */}
          <div className="flex items-center gap-1 p-1 bg-slate-100 rounded-xl border border-slate-200/70">
            <button
              type="button"
              onClick={() => setDensity('comfortable')}
              className={`px-2.5 py-1 rounded-lg text-xs font-bold transition-colors whitespace-nowrap flex items-center gap-1 ${
                density === 'comfortable' ? 'bg-white text-slate-900 shadow-sm' : 'text-slate-600 hover:text-slate-900'
              }`}
            >
              <SlidersHorizontal size={12} /> Confortável
            </button>
            <button
              type="button"
              onClick={() => setDensity('compact')}
              className={`px-2.5 py-1 rounded-lg text-xs font-bold transition-colors whitespace-nowrap ${
                density === 'compact' ? 'bg-white text-slate-900 shadow-sm' : 'text-slate-600 hover:text-slate-900'
              }`}
            >
              Compacto
            </button>
          </div>

          {/* Bulk Delete Zero-Stock Button (Admin) */}
          {isAlmoxarifado && (
            <button
              type="button"
              onClick={toggleBulkZeroMode}
              disabled={!bulkDeleteMode && summaryCounts.zeroCount === 0}
              className={`px-3.5 py-2 rounded-xl text-xs font-bold flex items-center gap-1.5 transition-colors whitespace-nowrap border ${
                bulkDeleteMode
                  ? 'bg-rose-600 text-white border-rose-600 hover:bg-rose-700'
                  : 'bg-rose-50 text-rose-700 border-rose-200 hover:bg-rose-100 disabled:opacity-45 disabled:cursor-not-allowed'
              }`}
            >
              <Trash2 size={14} />
              <span>{bulkDeleteMode ? 'Sair da Limpeza' : `Apagar zerados (${summaryCounts.zeroCount})`}</span>
            </button>
          )}
        </div>

        {/* Bulk Delete Action Bar */}
        {bulkDeleteMode && isAlmoxarifado && (
          <div className="flex flex-wrap items-center justify-between gap-3 bg-rose-50 border border-rose-200 rounded-2xl px-4 py-2.5">
            <div className="flex items-center gap-3 text-xs">
              <span className="font-bold text-rose-900">
                Modo de limpeza de zerados: marque os materiais sem uso para enviar à Lixeira (histórico preservado).
              </span>
            </div>
            <div className="flex flex-wrap items-center gap-2">
              <button
                type="button"
                onClick={() => {
                  if (selectedZeroKeys.size === zeroMaterials.length) {
                    setSelectedZeroKeys(new Set());
                  } else {
                    setSelectedZeroKeys(new Set(zeroMaterials.map(m => m.key)));
                  }
                }}
                className="px-3 py-1.5 bg-white border border-rose-200 text-rose-800 rounded-lg text-xs font-bold hover:bg-rose-100"
              >
                {selectedZeroKeys.size === zeroMaterials.length && zeroMaterials.length > 0
                  ? 'Desmarcar todos'
                  : `Selecionar todos (${zeroMaterials.length})`}
              </button>
              <button
                type="button"
                disabled={selectedZeroKeys.size === 0 || isProcessingDelete}
                onClick={handleBulkDeleteConfirmed}
                className="px-3.5 py-1.5 bg-rose-600 hover:bg-rose-700 text-white rounded-lg text-xs font-bold disabled:opacity-50"
              >
                Enviar para Lixeira ({selectedZeroKeys.size})
              </button>
              <button
                type="button"
                onClick={() => {
                  setBulkDeleteMode(false);
                  setSelectedZeroKeys(new Set());
                }}
                className="px-3 py-1.5 bg-white border border-slate-200 text-slate-700 rounded-lg text-xs font-bold hover:bg-slate-50"
              >
                Cancelar
              </button>
            </div>
          </div>
        )}
      </div>

      {/* Consolidated Inventory Table */}
      <div className="bg-white rounded-3xl border border-slate-200 overflow-hidden">
        {filteredMaterials.length === 0 ? (
          <div className="p-14 text-center">
            <Package size={40} className="mx-auto text-slate-300 mb-3" />
            <p className="text-sm font-bold text-slate-800">Nenhum material encontrado</p>
            <p className="text-xs text-slate-500 mt-1">
              Ajuste a busca, a categoria ou limpe o filtro rápido ativo.
            </p>
            {(quickFilter !== 'all' || categoryFilter !== 'all' || searchTerm) && (
              <button
                type="button"
                onClick={() => {
                  setQuickFilter('all');
                  setCategoryFilter('all');
                  setSearchTerm('');
                }}
                className="mt-4 px-4 py-2 bg-slate-900 text-white rounded-xl text-xs font-bold hover:bg-slate-800"
              >
                Mostrar todos os materiais
              </button>
            )}
          </div>
        ) : (
          <div className="overflow-x-auto w-full">
            <table className="w-full text-left border-collapse min-w-[1100px]">
              <thead>
                <tr className="bg-slate-50 border-b border-slate-200 text-[11px] font-bold text-slate-500 uppercase tracking-wider">
                  {bulkDeleteMode && <th className="px-3 py-3 w-10 text-center">Sel.</th>}
                  <th className="px-4 py-3">Material / Insumo</th>
                  <th className="px-4 py-3">Categoria • Fornecedor</th>
                  {hasFullView && <th className="px-4 py-3 text-right">Preço Un.</th>}
                  <th className="px-4 py-3">Saldo / Mínimo</th>
                  <th className="px-4 py-3 text-right">Duração (90d)</th>
                  <th className="px-4 py-3">Situação</th>
                  <th className="px-4 py-3 text-right">Ações</th>
                </tr>
              </thead>
              <tbody className="divide-y divide-slate-100 text-xs">
                {displayRowsWithDividers.map(entry => {
                  if (entry.type === 'divider') {
                    return (
                      <tr key={entry.key} className="bg-slate-50/90 border-y border-slate-200">
                        <td
                          colSpan={(hasFullView ? 7 : 6) + (bulkDeleteMode ? 1 : 0)}
                          className="px-4 py-2 text-xs font-extrabold text-slate-700"
                        >
                          <div className="flex items-center justify-between">
                            <span className="flex items-center gap-2">
                              <Calendar size={13} className="text-blue-600" />
                              {entry.label}
                            </span>
                            <span className="text-[11px] font-semibold text-slate-500 tabular-nums">
                              {entry.count} {entry.count === 1 ? 'material' : 'materiais'}
                            </span>
                          </div>
                        </td>
                      </tr>
                    );
                  }

                  const m = entry.material;
                  const isExpanded = expandedKeys.has(m.key);
                  const batchIds = m.batches.map(b => b.id).filter(Boolean);
                  const oldNames = Array.from(new Set(m.batches.map(b => b.name)));

                  // Progress ratio against 2x min_quantity or min_quantity
                  const progressMax = m.min_quantity > 0 ? m.min_quantity * 2 : Math.max(1, m.total_quantity);
                  const progressPct = m.total_quantity <= 0 ? 0 : Math.min(100, Math.round((m.total_quantity / progressMax) * 100));
                  const barColor =
                    m.situation === 'zero'
                      ? 'bg-rose-600'
                      : m.situation === 'low'
                        ? 'bg-amber-500'
                        : 'bg-emerald-600';

                  const firstAvailableExitBatch = m.batches.find(b => (Number(b.quantity) || 0) > 0);

                  return (
                    <React.Fragment key={m.key}>
                      <tr
                        onClick={() => toggleExpand(m.key)}
                        className={`hover:bg-slate-50/80 transition-colors cursor-pointer group/row ${
                          m.situation === 'zero' ? 'bg-rose-50/20' : ''
                        }`}
                      >
                        {bulkDeleteMode && (
                          <td className={`px-3 ${cellPadY} text-center`} onClick={e => e.stopPropagation()}>
                            {m.total_quantity <= 0 ? (
                              <input
                                type="checkbox"
                                checked={selectedZeroKeys.has(m.key)}
                                onChange={() => {
                                  setSelectedZeroKeys(prev => {
                                    const next = new Set(prev);
                                    if (next.has(m.key)) next.delete(m.key);
                                    else next.add(m.key);
                                    return next;
                                  });
                                }}
                                className="w-4 h-4 rounded border-slate-300 text-rose-600 focus:ring-rose-500 cursor-pointer"
                                aria-label={`Selecionar ${m.name} para lixeira`}
                              />
                            ) : (
                              <span className="text-slate-300">—</span>
                            )}
                          </td>
                        )}

                        {/* 1. Material / Insumo */}
                        <td className={`px-4 ${cellPadY} max-w-[300px]`}>
                          <div className="flex items-start gap-2.5">
                            <span
                              className={`mt-0.5 p-1 rounded-lg bg-slate-100 text-slate-500 group-hover/row:bg-blue-100 group-hover/row:text-blue-700 transition-transform shrink-0 ${
                                isExpanded ? 'rotate-90 bg-blue-100 text-blue-700' : ''
                              }`}
                            >
                              <ChevronRight size={14} />
                            </span>

                            {isAlmoxarifado && editingName?.key === m.key ? (
                              <div
                                className="flex flex-col gap-1.5 bg-slate-50 border border-slate-200 rounded-xl p-2 min-w-[220px]"
                                onClick={e => e.stopPropagation()}
                              >
                                <div className="flex items-center gap-1.5">
                                  <input
                                    type="text"
                                    value={editingName.value}
                                    onChange={e => setEditingName({ ...editingName, value: e.target.value })}
                                    className="flex-1 px-2.5 py-1 bg-white border border-slate-300 rounded-lg text-xs font-bold text-slate-900"
                                    autoFocus
                                  />
                                  <button
                                    type="button"
                                    onClick={async () => {
                                      const trimmed = editingName.value.trim();
                                      if (trimmed) {
                                        await onUpdateMaterialName(editingName.batchIds, editingName.oldNames, trimmed);
                                      }
                                      setEditingName(null);
                                    }}
                                    className="p-1 text-emerald-600 hover:bg-emerald-50 rounded-md"
                                    title="Salvar"
                                  >
                                    <Check size={15} />
                                  </button>
                                  <button
                                    type="button"
                                    onClick={() => setEditingName(null)}
                                    className="p-1 text-rose-600 hover:bg-rose-50 rounded-md"
                                    title="Cancelar"
                                  >
                                    <X size={15} />
                                  </button>
                                </div>
                              </div>
                            ) : (
                              <div className="min-w-0 flex-1">
                                <div className="flex items-center gap-1.5 group/name">
                                  <span className="font-bold text-slate-900 text-xs sm:text-sm leading-snug group-hover/row:text-blue-700 transition-colors">
                                    {m.name}
                                  </span>
                                  {isAlmoxarifado && (
                                    <button
                                      type="button"
                                      onClick={e => {
                                        e.stopPropagation();
                                        setEditingName({
                                          key: m.key,
                                          batchIds,
                                          oldNames,
                                          value: m.name,
                                          category: m.category
                                        });
                                      }}
                                      className="opacity-0 group-hover/name:opacity-100 p-1 text-slate-400 hover:text-blue-700 rounded transition-opacity shrink-0"
                                      title="Editar nome do material"
                                    >
                                      <Edit2 size={13} />
                                    </button>
                                  )}
                                </div>
                                <div className="text-[11px] text-slate-500 mt-0.5 flex flex-wrap items-center gap-x-1.5">
                                  {m.code && <span className="font-mono">Cód: {m.code}</span>}
                                  {m.code && <span aria-hidden="true">·</span>}
                                  <span className="font-semibold text-slate-600">{extractShortUnit(m.unit_measure)}</span>
                                  {m.batches.some(b => b.medication_type) && (
                                    <>
                                      <span aria-hidden="true">·</span>
                                      <span>
                                        {Array.from(new Set(m.batches.map(b => b.medication_type).filter(Boolean))).join(', ')}
                                      </span>
                                    </>
                                  )}
                                </div>
                              </div>
                            )}
                          </div>
                        </td>

                        {/* 2. Categoria • Fornecedor */}
                        <td className={`px-4 ${cellPadY}`} onClick={e => e.stopPropagation()}>
                          {isAlmoxarifado && editingCategory?.key === m.key ? (
                            <div className="flex flex-col gap-1.5 bg-slate-50 border border-slate-200 rounded-xl p-2 min-w-[190px]">
                              <select
                                value={editingCategory.value}
                                onChange={e => setEditingCategory({ ...editingCategory, value: e.target.value })}
                                className="w-full px-2 py-1 bg-white border border-slate-300 rounded-lg text-xs font-bold text-slate-800"
                              >
                                {availableCategories.map(cat => (
                                  <option key={cat} value={cat}>{cat}</option>
                                ))}
                                <option value="__NEW__">+ Nova categoria...</option>
                              </select>
                              {editingCategory.value === '__NEW__' && (
                                <input
                                  type="text"
                                  placeholder="Nome da nova categoria"
                                  value={editingCategory.customValue}
                                  onChange={e => setEditingCategory({ ...editingCategory, customValue: e.target.value })}
                                  className="w-full px-2 py-1 bg-white border border-slate-300 rounded-lg text-xs font-bold"
                                  autoFocus
                                />
                              )}
                              <div className="flex items-center gap-1">
                                <button
                                  type="button"
                                  onClick={async () => {
                                    const nextCat =
                                      editingCategory.value === '__NEW__'
                                        ? editingCategory.customValue.trim()
                                        : editingCategory.value;
                                    if (nextCat) {
                                      await onUpdateMaterialCategory(editingCategory.batchIds, nextCat);
                                    }
                                    setEditingCategory(null);
                                  }}
                                  className="flex-1 py-1 bg-emerald-600 hover:bg-emerald-700 text-white rounded-lg text-[11px] font-bold"
                                >
                                  Salvar
                                </button>
                                <button
                                  type="button"
                                  onClick={() => setEditingCategory(null)}
                                  className="px-2 py-1 bg-slate-200 hover:bg-slate-300 text-slate-700 rounded-lg text-[11px] font-bold"
                                >
                                  Cancelar
                                </button>
                              </div>
                            </div>
                          ) : (
                            <div className="flex items-start gap-1.5 group/cat">
                              <div className="min-w-0">
                                <p className="font-bold text-slate-800 leading-snug">{m.category}</p>
                                <p className="text-[11px] text-slate-500 truncate max-w-[190px]" title={m.supplier}>
                                  {m.supplier}
                                </p>
                              </div>
                              {isAlmoxarifado && (
                                <button
                                  type="button"
                                  onClick={() =>
                                    setEditingCategory({
                                      key: m.key,
                                      batchIds,
                                      value: m.category || availableCategories[0] || 'Expediente',
                                      customValue: ''
                                    })
                                  }
                                  className="opacity-0 group-hover/cat:opacity-100 p-1 text-slate-400 hover:text-blue-700 rounded transition-opacity shrink-0"
                                  title="Alterar categoria"
                                >
                                  <Edit2 size={12} />
                                </button>
                              )}
                            </div>
                          )}
                        </td>

                        {/* 3. Preço Un. */}
                        {hasFullView && (
                          <td className={`px-4 ${cellPadY} text-right font-bold text-slate-900 tabular-nums whitespace-nowrap`}>
                            {m.unit_price > 0 ? formatCurrency(m.unit_price) : <span className="text-slate-400 font-normal">---</span>}
                          </td>
                        )}

                        {/* 4. Saldo / Mínimo */}
                        <td className={`px-4 ${cellPadY} whitespace-nowrap`}>
                          <div className="flex items-baseline gap-2 tabular-nums">
                            <span
                              className={`text-sm font-extrabold ${
                                m.situation === 'zero'
                                  ? 'text-rose-700'
                                  : m.situation === 'low'
                                    ? 'text-amber-700'
                                    : 'text-slate-900'
                              }`}
                            >
                              {formatNumber(m.total_quantity)}
                            </span>
                            <span className="text-[11px] text-slate-500 font-medium">
                              Mín: {formatNumber(m.min_quantity)}
                            </span>
                          </div>
                          <div className="w-28 h-1.5 bg-slate-100 rounded-full overflow-hidden mt-1">
                            <div
                              className={`h-full rounded-full transition-all ${barColor}`}
                              style={{ width: `${m.total_quantity <= 0 ? 100 : Math.max(8, progressPct)}%` }}
                            />
                          </div>
                          <p className="text-[11px] text-slate-500 mt-0.5 tabular-nums">
                            {m.batches.length} {m.batches.length === 1 ? 'lote' : 'lotes'}
                          </p>
                        </td>

                        {/* 5. Duração (90d) */}
                        <td className={`px-4 ${cellPadY} text-right tabular-nums whitespace-nowrap`}>
                          <p
                            className={`font-extrabold ${
                              m.total_quantity <= 0
                                ? 'text-rose-700'
                                : m.durationWeeks !== 'infinite' && m.durationWeeks <= 4
                                  ? 'text-rose-700'
                                  : m.durationWeeks !== 'infinite' && m.durationWeeks <= 8
                                    ? 'text-amber-700'
                                    : 'text-slate-800'
                            }`}
                          >
                            {m.durationWeeks === 'infinite' ? '∞' : `${m.durationWeeks.toFixed(1)} sem`}
                          </p>
                          <p className="text-[11px] text-slate-500">{m.predictedEndLabel}</p>
                        </td>

                        {/* 6. Situação */}
                        <td className={`px-4 ${cellPadY} whitespace-nowrap`}>
                          <div className="flex items-center gap-1.5">
                            <span
                              className={`w-2 h-2 rounded-full shrink-0 ${
                                m.situation === 'zero'
                                  ? 'bg-rose-600'
                                  : m.situation === 'low'
                                    ? 'bg-amber-500'
                                    : 'bg-emerald-600'
                              }`}
                            />
                            <span
                              className={`font-bold ${
                                m.situation === 'zero'
                                  ? 'text-rose-700'
                                  : m.situation === 'low'
                                    ? 'text-amber-700'
                                    : 'text-emerald-700'
                              }`}
                            >
                              {m.situation === 'zero' ? 'Zerado' : m.situation === 'low' ? 'Estoque Baixo' : 'Normal'}
                            </span>
                          </div>
                          {m.hasExpiring60d && (
                            <p className="text-[11px] font-bold text-rose-600 mt-0.5 flex items-center gap-1">
                              <AlertTriangle size={11} />
                              {m.hasExpiredWithStock ? 'Lote vencido / Próx.' : 'Validade próxima'}
                            </p>
                          )}
                        </td>

                        {/* 7. Ações */}
                        <td className={`px-4 ${cellPadY} text-right whitespace-nowrap`} onClick={e => e.stopPropagation()}>
                          <div className="inline-flex items-center justify-end gap-1.5">
                            {isAlmoxarifado && m.total_quantity <= 0 && (
                              confirmDeleteMaterialKey === m.key ? (
                                <div className="inline-flex items-center gap-1 bg-rose-50 border border-rose-200 rounded-lg px-1.5 py-1">
                                  <button
                                    type="button"
                                    disabled={isProcessingDelete}
                                    onClick={() => handleConfirmDirectDeleteMaterial(m)}
                                    className="px-2 py-0.5 bg-rose-600 hover:bg-rose-700 text-white rounded text-[11px] font-bold"
                                  >
                                    Confirmar
                                  </button>
                                  <button
                                    type="button"
                                    onClick={() => setConfirmDeleteMaterialKey(null)}
                                    className="px-2 py-0.5 bg-white border border-slate-200 text-slate-700 rounded text-[11px] font-bold"
                                  >
                                    Cancelar
                                  </button>
                                </div>
                              ) : (
                                <button
                                  type="button"
                                  onClick={() => setConfirmDeleteMaterialKey(m.key)}
                                  className="px-2.5 py-1.5 bg-rose-50 hover:bg-rose-100 text-rose-700 border border-rose-200 rounded-lg text-[11px] font-bold transition-colors"
                                  title="Enviar material zerado para a Lixeira"
                                >
                                  Excluir
                                </button>
                              )
                            )}

                            {canMutateStock && (
                              <>
                                <button
                                  type="button"
                                  onClick={() =>
                                    onOpenNewEntryForMaterial({
                                      name: m.name,
                                      category: m.category,
                                      supplier: m.supplier === 'Não informado' ? '' : m.supplier,
                                      unit_measure: m.unit_measure,
                                      origin: m.origin,
                                      unit_price: m.unit_price,
                                      min_quantity: m.min_quantity,
                                      medication_type: m.batches[0]?.medication_type
                                    })
                                  }
                                  className="px-2.5 py-1.5 bg-emerald-50 hover:bg-emerald-100 text-emerald-800 border border-emerald-200 rounded-lg text-[11px] font-bold transition-colors"
                                  title="Registrar entrada deste material"
                                >
                                  + Entrada
                                </button>
                                <button
                                  type="button"
                                  disabled={m.total_quantity <= 0 || !firstAvailableExitBatch}
                                  onClick={() => firstAvailableExitBatch && onOpenBatchExit(firstAvailableExitBatch)}
                                  className="px-2.5 py-1.5 bg-blue-50 hover:bg-blue-100 text-blue-800 border border-blue-200 rounded-lg text-[11px] font-bold transition-colors disabled:opacity-40 disabled:cursor-not-allowed"
                                  title={m.total_quantity <= 0 ? 'Sem saldo para saída' : 'Registrar saída deste material'}
                                >
                                  - Saída
                                </button>
                              </>
                            )}
                          </div>
                        </td>
                      </tr>

                      {/* 5. Expanded Batch Sub-table */}
                      {isExpanded && (
                        <tr className="bg-slate-50/70">
                          <td
                            colSpan={(hasFullView ? 7 : 6) + (bulkDeleteMode ? 1 : 0)}
                            className="px-4 py-3 sm:px-8"
                          >
                            <div className="bg-white rounded-2xl border border-slate-200 overflow-hidden">
                              <div className="px-4 py-2.5 bg-slate-50 border-b border-slate-200 flex items-center justify-between">
                                <span className="text-[11px] font-extrabold text-slate-700 uppercase tracking-wider">
                                  Lotes de {m.name} ({m.batches.length})
                                </span>
                                <span className="text-[11px] text-slate-500">
                                  Ordenados por vencimento (FEFO)
                                </span>
                              </div>
                              <div className="overflow-x-auto w-full">
                                <table className="w-full text-left border-collapse text-xs">
                                  <thead>
                                    <tr className="border-b border-slate-100 text-[11px] font-bold text-slate-500">
                                      <th className="px-4 py-2">Lote</th>
                                      <th className="px-4 py-2">Validade</th>
                                      <th className="px-4 py-2">Fornecedor do Lote</th>
                                      {hasFullView && <th className="px-4 py-2 text-right">Preço Unitário</th>}
                                      <th className="px-4 py-2 text-right">Saldo do Lote</th>
                                      <th className="px-4 py-2 text-right">Ações do Lote</th>
                                    </tr>
                                  </thead>
                                  <tbody className="divide-y divide-slate-100">
                                    {m.batches.map(batch => {
                                      const expDate = parseSafeDate(batch.expiry_date);
                                      const daysToExp = expDate
                                        ? differenceInCalendarDays(startOfDay(expDate), startOfDay(today))
                                        : null;
                                      const batchQty = Number(batch.quantity) || 0;
                                      const isExpHighlight = batchQty > 0 && daysToExp !== null && daysToExp <= 60;

                                      return (
                                        <tr key={batch.id} className="hover:bg-slate-50/70">
                                          <td className="px-4 py-2.5">
                                            <div className="flex flex-wrap items-center gap-1.5">
                                              <span className="font-mono font-bold text-slate-900">
                                                {batch.batch_number || 'Sem lote'}
                                              </span>
                                              <span className="text-slate-400">·</span>
                                              <span className="text-slate-600 font-medium">
                                                {batch.unit_measure || extractShortUnit(m.unit_measure)}
                                              </span>
                                              <span className="text-slate-400">·</span>
                                              <span className="text-slate-500">
                                                {batch.origin === 'contract'
                                                  ? 'Contrato'
                                                  : batch.origin === 'donation'
                                                    ? 'Doação'
                                                    : 'Extra'}
                                              </span>
                                            </div>
                                            {batch.description && (
                                              <p className="text-[11px] text-slate-400 mt-0.5">{batch.description}</p>
                                            )}
                                          </td>

                                          <td className="px-4 py-2.5 whitespace-nowrap">
                                            {batch.expiry_date === 'Indeterminada' ? (
                                              <span className="font-bold text-blue-700">Indeterminada</span>
                                            ) : expDate ? (
                                              <span
                                                className={`font-bold tabular-nums ${
                                                  isExpHighlight ? 'text-rose-600' : 'text-slate-700'
                                                }`}
                                              >
                                                {format(expDate, 'dd/MM/yyyy')}
                                                {batchQty > 0 && daysToExp !== null && daysToExp < 0 && ' (Vencido)'}
                                                {batchQty > 0 && daysToExp !== null && daysToExp >= 0 && daysToExp <= 60 && ` (${daysToExp}d)`}
                                              </span>
                                            ) : (
                                              <span className="text-slate-400 italic">N/A</span>
                                            )}
                                          </td>

                                          <td className="px-4 py-2.5 text-slate-700">
                                            {hasFullView ? (batch.supplier || '---') : '---'}
                                          </td>

                                          {hasFullView && (
                                            <td className="px-4 py-2.5 text-right tabular-nums">
                                              {isAlmoxarifado && editingBatchPrice?.id === batch.id ? (
                                                <div className="inline-flex items-center justify-end gap-1">
                                                  <input
                                                    type="number"
                                                    step="0.01"
                                                    min="0"
                                                    value={editingBatchPrice.price}
                                                    onChange={e =>
                                                      setEditingBatchPrice({
                                                        ...editingBatchPrice,
                                                        price: parseFloat(e.target.value) || 0
                                                      })
                                                    }
                                                    className="w-24 px-2 py-1 bg-white border border-slate-300 rounded-lg text-right font-bold text-xs"
                                                    autoFocus
                                                  />
                                                  <button
                                                    type="button"
                                                    onClick={async () => {
                                                      await onUpdateBatchPrice(batch, editingBatchPrice.price);
                                                      setEditingBatchPrice(null);
                                                    }}
                                                    className="p-1 text-emerald-600 hover:bg-emerald-50 rounded"
                                                    title="Salvar preço"
                                                  >
                                                    <Check size={14} />
                                                  </button>
                                                  <button
                                                    type="button"
                                                    onClick={() => setEditingBatchPrice(null)}
                                                    className="p-1 text-rose-600 hover:bg-rose-50 rounded"
                                                    title="Cancelar"
                                                  >
                                                    <X size={14} />
                                                  </button>
                                                </div>
                                              ) : (
                                                <div className="inline-flex items-center justify-end gap-1 group/bprice">
                                                  <span className="font-bold text-slate-900">
                                                    {formatCurrency(Number(batch.unit_price) || 0)}
                                                  </span>
                                                  {isAlmoxarifado && (
                                                    <button
                                                      type="button"
                                                      onClick={() =>
                                                        setEditingBatchPrice({
                                                          id: batch.id,
                                                          price: Number(batch.unit_price) || 0
                                                        })
                                                      }
                                                      className="opacity-0 group-hover/bprice:opacity-100 p-1 text-slate-400 hover:text-blue-700 rounded transition-opacity"
                                                      title="Editar preço do lote"
                                                    >
                                                      <Edit2 size={12} />
                                                    </button>
                                                  )}
                                                </div>
                                              )}
                                            </td>
                                          )}

                                          <td className="px-4 py-2.5 text-right tabular-nums">
                                            {isAlmoxarifado && editingBatchQty?.id === batch.id ? (
                                              <div className="inline-flex items-center justify-end gap-1">
                                                <input
                                                  type="number"
                                                  min="0"
                                                  value={editingBatchQty.quantity}
                                                  onChange={e =>
                                                    setEditingBatchQty({
                                                      ...editingBatchQty,
                                                      quantity: Math.max(0, parseInt(e.target.value, 10) || 0)
                                                    })
                                                  }
                                                  className="w-20 px-2 py-1 bg-white border border-slate-300 rounded-lg text-right font-bold text-xs"
                                                  autoFocus
                                                />
                                                <button
                                                  type="button"
                                                  onClick={async () => {
                                                    await onUpdateBatchQuantity(batch, editingBatchQty.quantity);
                                                    setEditingBatchQty(null);
                                                  }}
                                                  className="p-1 text-emerald-600 hover:bg-emerald-50 rounded"
                                                  title="Salvar saldo"
                                                >
                                                  <Check size={14} />
                                                </button>
                                                <button
                                                  type="button"
                                                  onClick={() => setEditingBatchQty(null)}
                                                  className="p-1 text-rose-600 hover:bg-rose-50 rounded"
                                                  title="Cancelar"
                                                >
                                                  <X size={14} />
                                                </button>
                                              </div>
                                            ) : (
                                              <div className="inline-flex items-center justify-end gap-1 group/bqty">
                                                <span
                                                  className={`font-extrabold ${
                                                    batchQty <= 0
                                                      ? 'text-rose-700'
                                                      : batchQty <= m.min_quantity
                                                        ? 'text-amber-700'
                                                        : 'text-slate-900'
                                                  }`}
                                                >
                                                  {formatNumber(batchQty)} un.
                                                </span>
                                                {isAlmoxarifado && (
                                                  <button
                                                    type="button"
                                                    onClick={() =>
                                                      setEditingBatchQty({ id: batch.id, quantity: batchQty })
                                                    }
                                                    className="opacity-0 group-hover/bqty:opacity-100 p-1 text-slate-400 hover:text-blue-700 rounded transition-opacity"
                                                    title="Editar saldo do lote"
                                                  >
                                                    <Edit2 size={12} />
                                                  </button>
                                                )}
                                              </div>
                                            )}
                                          </td>

                                          <td className="px-4 py-2.5 text-right whitespace-nowrap">
                                            <div className="inline-flex items-center justify-end gap-1">
                                              <button
                                                type="button"
                                                onClick={() => setBatchHistoryTarget(batch)}
                                                className="p-1.5 text-slate-600 bg-slate-100 hover:bg-slate-200 rounded-lg transition-colors"
                                                title="Ver histórico de saídas do lote"
                                              >
                                                <History size={14} />
                                              </button>
                                              {canMutateStock && (
                                                <>
                                                  <button
                                                    type="button"
                                                    onClick={() => onOpenBatchEntry(batch)}
                                                    className="p-1.5 text-emerald-700 bg-emerald-50 hover:bg-emerald-100 border border-emerald-200 rounded-lg transition-colors"
                                                    title="Adicionar entrada neste lote"
                                                  >
                                                    <Plus size={14} />
                                                  </button>
                                                  <button
                                                    type="button"
                                                    disabled={batchQty <= 0}
                                                    onClick={() => onOpenBatchExit(batch)}
                                                    className="p-1.5 text-blue-700 bg-blue-50 hover:bg-blue-100 border border-blue-200 rounded-lg transition-colors disabled:opacity-40 disabled:cursor-not-allowed"
                                                    title="Registrar saída deste lote"
                                                  >
                                                    <ArrowUpRight size={14} />
                                                  </button>
                                                </>
                                              )}
                                              {isAlmoxarifado && batchQty <= 0 && (
                                                confirmDeleteBatchId === batch.id ? (
                                                  <span className="inline-flex items-center gap-1 ml-1">
                                                    <button
                                                      type="button"
                                                      disabled={isProcessingDelete}
                                                      onClick={() => handleConfirmDeleteBatch(batch)}
                                                      className="px-2 py-1 bg-rose-600 text-white rounded text-[11px] font-bold"
                                                    >
                                                      Confirmar
                                                    </button>
                                                    <button
                                                      type="button"
                                                      onClick={() => setConfirmDeleteBatchId(null)}
                                                      className="px-2 py-1 bg-slate-200 text-slate-700 rounded text-[11px] font-bold"
                                                    >
                                                      Cancelar
                                                    </button>
                                                  </span>
                                                ) : (
                                                  <button
                                                    type="button"
                                                    onClick={() => setConfirmDeleteBatchId(batch.id)}
                                                    className="p-1.5 text-rose-600 bg-rose-50 hover:bg-rose-100 border border-rose-200 rounded-lg transition-colors"
                                                    title="Excluir lote zerado"
                                                  >
                                                    <Trash2 size={14} />
                                                  </button>
                                                )
                                              )}
                                            </div>
                                          </td>
                                        </tr>
                                      );
                                    })}
                                  </tbody>
                                </table>
                              </div>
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
        )}
      </div>

      {/* Modal: Histórico de Saídas do Lote */}
      {batchHistoryTarget && (
        <div className="fixed inset-0 bg-black/40 backdrop-blur-sm z-50 flex items-center justify-center p-4">
          <div className="bg-white w-full max-w-2xl rounded-3xl border border-slate-200 p-6 shadow-2xl space-y-4 max-h-[85vh] flex flex-col">
            <div className="flex items-start justify-between gap-3 border-b border-slate-100 pb-4">
              <div>
                <h3 className="text-base font-extrabold text-slate-900">
                  Histórico de Saídas do Lote
                </h3>
                <p className="text-xs text-slate-500 mt-0.5">
                  {batchHistoryTarget.name} · Lote: <span className="font-mono font-bold text-slate-700">{batchHistoryTarget.batch_number || 'Sem lote'}</span>
                </p>
              </div>
              <button
                type="button"
                onClick={() => setBatchHistoryTarget(null)}
                className="p-1.5 hover:bg-slate-100 rounded-xl text-slate-500"
              >
                <X size={18} />
              </button>
            </div>

            <div className="overflow-y-auto flex-1">
              {batchExitTransactions.length === 0 ? (
                <div className="p-10 text-center text-xs text-slate-500">
                  Nenhuma saída registrada para este lote.
                </div>
              ) : (
                <table className="w-full text-left border-collapse text-xs">
                  <thead>
                    <tr className="bg-slate-50 border-b border-slate-200 text-[11px] font-bold text-slate-500 uppercase">
                      <th className="px-3 py-2.5">Data</th>
                      <th className="px-3 py-2.5">Setor / Destino</th>
                      <th className="px-3 py-2.5">Motivo</th>
                      <th className="px-3 py-2.5 text-right">Qtd.</th>
                      <th className="px-3 py-2.5">Responsável</th>
                    </tr>
                  </thead>
                  <tbody className="divide-y divide-slate-100">
                    {batchExitTransactions.map(tx => (
                      <tr key={tx.id}>
                        <td className="px-3 py-2.5 tabular-nums whitespace-nowrap text-slate-700">
                          {format(new Date(tx.date), 'dd/MM/yyyy HH:mm')}
                        </td>
                        <td className="px-3 py-2.5 font-semibold text-slate-900">
                          {tx.sector || '---'}
                        </td>
                        <td className="px-3 py-2.5 text-slate-600">
                          {tx.exitReason === 'doacao'
                            ? 'Doação'
                            : tx.exitReason === 'vencido'
                              ? 'Vencimento'
                              : tx.exitReason === 'perda'
                                ? 'Perda/Avaria'
                                : 'Consumo'}
                        </td>
                        <td className="px-3 py-2.5 text-right font-extrabold text-rose-700 tabular-nums">
                          -{formatNumber(tx.quantity)}
                        </td>
                        <td className="px-3 py-2.5 text-slate-500">
                          {tx.responsible || '---'}
                        </td>
                      </tr>
                    ))}
                  </tbody>
                </table>
              )}
            </div>
          </div>
        </div>
      )}

      {/* Modal: Balanço de Estoque */}
      {showBalanceModal && isAlmoxarifado && (
        <div className="fixed inset-0 bg-black/40 backdrop-blur-sm z-50 flex items-center justify-center p-4">
          <div className="bg-white w-full max-w-4xl rounded-3xl border border-slate-200 p-6 shadow-2xl space-y-4 max-h-[88vh] flex flex-col">
            <div className="flex flex-wrap items-start justify-between gap-3 border-b border-slate-100 pb-4">
              <div>
                <h3 className="text-lg font-extrabold text-slate-900">
                  Balanço de Estoque — {inventoryLocation}
                </h3>
                <p className="text-xs text-slate-500 mt-0.5">
                  Imprima a ficha de contagem física ou informe as quantidades apuradas para ajustar o saldo dos lotes.
                </p>
              </div>
              <div className="flex items-center gap-2">
                <button
                  type="button"
                  onClick={handlePrintBalanceSheetPDF}
                  className="px-3.5 py-2 bg-slate-100 hover:bg-slate-200 text-slate-800 rounded-xl text-xs font-bold flex items-center gap-1.5"
                >
                  <Printer size={14} /> Imprimir Ficha PDF
                </button>
                <button
                  type="button"
                  onClick={() => setShowBalanceModal(false)}
                  className="p-1.5 hover:bg-slate-100 rounded-xl text-slate-500"
                >
                  <X size={18} />
                </button>
              </div>
            </div>

            <div className="relative">
              <Search size={14} className="absolute left-3.5 top-1/2 -translate-y-1/2 text-slate-400" />
              <input
                type="text"
                value={balanceSearch}
                onChange={e => setBalanceSearch(e.target.value)}
                placeholder="Filtrar lotes no balanço..."
                className="w-full pl-9 pr-3 py-2 bg-slate-50 border border-slate-200 rounded-xl text-xs font-semibold text-slate-800"
              />
            </div>

            <div className="overflow-y-auto flex-1 border border-slate-200 rounded-2xl">
              <table className="w-full text-left border-collapse text-xs">
                <thead className="sticky top-0 bg-slate-50 border-b border-slate-200 text-[11px] font-bold text-slate-500 uppercase">
                  <tr>
                    <th className="px-4 py-2.5">Material</th>
                    <th className="px-4 py-2.5">Lote</th>
                    <th className="px-4 py-2.5 text-right">Saldo Sistema</th>
                    <th className="px-4 py-2.5 text-right">Contagem Física</th>
                    <th className="px-4 py-2.5 text-right">Diferença</th>
                  </tr>
                </thead>
                <tbody className="divide-y divide-slate-100">
                  {balanceBatches.map(b => {
                    const current = Number(b.quantity) || 0;
                    const raw = balanceCounts[b.id];
                    const hasVal = raw !== undefined && raw.trim() !== '';
                    const counted = hasVal ? Math.max(0, Math.floor(Number(raw) || 0)) : current;
                    const diff = hasVal ? counted - current : 0;

                    return (
                      <tr key={b.id} className="hover:bg-slate-50/60">
                        <td className="px-4 py-2.5 font-bold text-slate-900">{b.name}</td>
                        <td className="px-4 py-2.5 font-mono text-slate-600">{b.batch_number || 'Sem lote'}</td>
                        <td className="px-4 py-2.5 text-right tabular-nums font-bold text-slate-700">
                          {formatNumber(current)}
                        </td>
                        <td className="px-4 py-2.5 text-right">
                          <input
                            type="number"
                            min="0"
                            placeholder={String(current)}
                            value={raw ?? ''}
                            onChange={e =>
                              setBalanceCounts(prev => ({ ...prev, [b.id]: e.target.value }))
                            }
                            className="w-24 px-2.5 py-1 bg-white border border-slate-300 rounded-lg text-right font-mono font-bold text-xs tabular-nums"
                          />
                        </td>
                        <td className="px-4 py-2.5 text-right tabular-nums font-bold">
                          {!hasVal || diff === 0 ? (
                            <span className="text-slate-400">0</span>
                          ) : diff > 0 ? (
                            <span className="text-emerald-700">+{formatNumber(diff)}</span>
                          ) : (
                            <span className="text-rose-700">{formatNumber(diff)}</span>
                          )}
                        </td>
                      </tr>
                    );
                  })}
                </tbody>
              </table>
            </div>

            <div className="flex items-center justify-between pt-2 border-t border-slate-100">
              <span className="text-xs text-slate-600 tabular-nums">
                {pendingBalanceAdjustments.length}{' '}
                {pendingBalanceAdjustments.length === 1 ? 'lote com divergência' : 'lotes com divergência'}
              </span>
              <div className="flex items-center gap-2">
                <button
                  type="button"
                  onClick={() => setShowBalanceModal(false)}
                  className="px-4 py-2 bg-slate-100 hover:bg-slate-200 text-slate-700 rounded-xl text-xs font-bold"
                >
                  Fechar
                </button>
                <button
                  type="button"
                  disabled={pendingBalanceAdjustments.length === 0 || isSavingBalance}
                  onClick={async () => {
                    setIsSavingBalance(true);
                    try {
                      await onApplyBalanceAdjustments(pendingBalanceAdjustments);
                      setShowBalanceModal(false);
                      setBalanceCounts({});
                    } finally {
                      setIsSavingBalance(false);
                    }
                  }}
                  className="px-4 py-2 bg-blue-600 hover:bg-blue-700 text-white rounded-xl text-xs font-bold disabled:opacity-50"
                >
                  {isSavingBalance
                    ? 'Aplicando...'
                    : `Aplicar Balanço (${pendingBalanceAdjustments.length})`}
                </button>
              </div>
            </div>
          </div>
        </div>
      )}
    </div>
  );
};
