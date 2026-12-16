export interface UserProfile {
  id: string;
  name: string;
  email: string;
  role: 'ADMIN' | 'SETOR' | 'LÍDER' | 'DIRECAO';
  sector?: string;
  allowedSectors?: string[];
}

export interface CategoryItem {
  id: string;
  name: string;
  createdAt?: string;
  updatedAt?: string;
  createdBy?: string;
}

export interface MaterialRequest {
  id: string;
  sector: string;
  date: string;
  status: 'PENDENTE' | 'APROVADO' | 'SEPARADO' | 'ENTREGUE' | 'RECUSADO' | 'EM_SEPARACAO' | 'DEVOLUCAO_PENDENTE' | 'DEVOLUCAO_APROVADA' | 'DEVOLUCAO_RECUSADA';
  observation?: string;
  adminObservation?: string;
  requesterEmail: string;
  deliveredAt?: string;
  deletedAt?: string;
  deletedBy?: string;
  isNewFlow?: boolean;
  isReturn?: boolean;
  returnReason?: string;
  originalRequestId?: string;
}

export interface RequestItem {
  id: string;
  request_id: string;
  product_id: string;
  product_name: string;
  quantity_requested: number;
  quantity_approved: number;
  quantity_returned?: number;
  batch_id?: string;
}

export interface Notification {
  id: string;
  userId: string;
  title: string;
  message: string;
  date: string;
  read: boolean;
  requestId?: string;
  type?: 'STOCK_ZERO' | 'SYSTEM' | 'REQUEST';
  itemName?: string;
  confirmedByAdmins?: string[];
}

export interface Item {
  id: string;
  name: string;
  description: string;
  quantity: number;
  min_quantity: number;
  expiry_date: string | null;
  origin: 'contract' | 'extra' | 'donation';
  unit_price: number;
  supplier: string | null;
  category: string | null;
  batch_number: string | null;
  location?: 'Almoxarifado' | 'Farmácia';
  room?: string;
  medication_type?: string;
  unit_measure?: string;
  deletedAt?: string;
  deletedBy?: string;
}

export interface Transaction {
  id: string;
  item_id: string;
  item_name: string;
  type: 'entry' | 'exit';
  origin: 'contract' | 'extra' | 'donation';
  quantity: number;
  sector?: string;
  location?: 'Almoxarifado' | 'Farmácia';
  room?: string;
  date: string;
  createdAt?: string;
  responsible?: string;
  responsibleEmail?: string;
  supplier?: string;
  deletedAt?: string;
  deletionReason?: string;
  deletedByEmail?: string;
  exitReason?: 'consumo' | 'doacao' | 'vencido' | 'perda';
  expiryReason?: string;
  donationUnitName?: string;
  donationUnitAddress?: string;
  donationUnitCNPJ?: string;
  donationRevisionDate?: string;
  donationNumber?: string;
  batch_number?: string;
  expiry_date?: string;
  isRetroactive?: boolean;
  isScheduled?: boolean;
  isReturn?: boolean;
  returnReason?: string;
  observation?: string;
}

export type PurchaseSafetyMargin = '0%' | '10%' | '20%' | '30d' | '60d';
export type PurchaseUrgency = 'ZERADO' | 'URGENTE' | 'PROGRAMAR' | 'SEGURO';
export type PurchaseTrend = 'Subindo' | 'Caindo' | 'Estável' | 'Sem histórico';
export type PurchaseAbcClass = 'A' | 'B' | 'C';
export type PurchasePlanStatus =
  | 'Rascunho'
  | 'Enviado para Compras'
  | 'Aprovado/Empenhado'
  | 'Concluído'
  | 'Cancelado';

export interface PurchasePlanItem {
  materialKey: string;
  code?: string;
  name: string;
  category: string;
  supplier: string;
  unitMeasure: string;
  abcClass: PurchaseAbcClass;
  urgency: PurchaseUrgency;
  validStock: number;
  dailyConsumption: number;
  monthlyConsumption: number;
  coverageDays: number | null;
  periodDemand: number;
  safetyStock: number;
  totalNeed: number;
  suggestedQty: number;
  plannedQty: number;
  receivedQty: number;
  unitPrice: number;
  estimatedValue: number;
  repressedDemand: number;
  trend: PurchaseTrend;
  observation?: string;
}

export interface PurchasePlan {
  id: string;
  title: string;
  protocol?: string;
  status: PurchasePlanStatus;
  observations?: string;
  horizonMonth: string;
  horizonDays: number;
  windowDays: 90 | 180 | 365;
  safetyMargin: PurchaseSafetyMargin;
  locationFilter: 'Almoxarifado' | 'Farmácia' | 'Todos';
  totalItems: number;
  totalUnits: number;
  totalEstimatedCost: number;
  items: PurchasePlanItem[];
  createdAt: string;
  updatedAt: string;
  createdBy: string;
  createdByName?: string;
}

export interface PurchaseHiddenItem {
  id: string;
  materialKey: string;
  name: string;
  category?: string;
  reason?: string;
  hiddenAt: string;
  hiddenBy: string;
}

