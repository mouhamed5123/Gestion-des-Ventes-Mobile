import { useState, useMemo, useCallback, useEffect } from 'react';
import * as XLSX from 'xlsx';

// eslint-disable-next-line @typescript-eslint/no-explicit-any
let deferredPrompt: any = null;

// ==================== TYPES ====================
interface Salesman {
  id: string;
  name: string;
  phone: string;
  email: string;
  zone: string;
}

interface Sale {
  id: string;
  salesmanId: string;
  date: string;
  amount: number;
  paidAmount: number;
  unpaidAmount: number;
  products: string;
  customerName: string;
  paymentMethod: 'cash' | 'credit' | 'check';
  notes: string;
}

interface Payment {
  id: string;
  debtId: string;
  amount: number;
  date: string;
  note: string;
}

interface CustomerDebt {
  id: string;
  salesmanId: string;
  customerName: string;
  amount: number;
  amountPaid: number;
  description: string;
  date: string;
  dueDate: string;
  status: 'pending' | 'partial' | 'paid';
}

interface Product {
  id: string;
  name: string;
  category: string;
  price: number;
  unit: string;
  stock: number;
  minStock: number;
}

interface SalesTarget {
  id: string;
  salesmanId: string;
  month: number;
  year: number;
  targetAmount: number;
}

type TabType = 'dashboard' | 'salesmen' | 'sales' | 'debts' | 'products' | 'targets' | 'export' | 'install';
type ModalType = 'none' | 'addSalesman' | 'editSalesman' | 'deleteSalesman'
  | 'addSale' | 'editSale' | 'deleteSale'
  | 'addDebt' | 'editDebt' | 'deleteDebt'
  | 'payDebt' | 'paymentHistory'
  | 'addProduct' | 'editProduct' | 'deleteProduct'
  | 'addTarget' | 'editTarget' | 'deleteTarget'
  | 'salesmanProfile' | 'cloudSync' | 'overdueAlerts' | 'invoice';

// ==================== INITIAL DATA ====================
const initialSalesmen: Salesman[] = [
  { id: '1', name: 'Ahmed Benali', phone: '0555 123 456', email: 'ahmed@email.com', zone: 'Alger Centre' },
  { id: '2', name: 'Karim Touati', phone: '0666 789 012', email: 'karim@email.com', zone: 'Blida' },
  { id: '3', name: 'Youcef Hamidi', phone: '0777 345 678', email: 'youcef@email.com', zone: 'Tipaza' },
];

const today = new Date().toISOString().split('T')[0];
const yesterday = new Date(Date.now() - 86400000).toISOString().split('T')[0];
const twoDaysAgo = new Date(Date.now() - 2 * 86400000).toISOString().split('T')[0];

const initialSales: Sale[] = [
  { id: '1', salesmanId: '1', date: today, amount: 45000, paidAmount: 45000, unpaidAmount: 0, products: 'Huile, Farine, Sucre', customerName: 'Épicerie El Baraka', paymentMethod: 'cash', notes: 'Livraison complète' },
  { id: '2', salesmanId: '1', date: today, amount: 32000, paidAmount: 0, unpaidAmount: 32000, products: 'Lait, Beurre, Fromage', customerName: 'Superette Amine', paymentMethod: 'credit', notes: 'Paiement à 15 jours' },
  { id: '3', salesmanId: '2', date: today, amount: 28000, paidAmount: 28000, unpaidAmount: 0, products: 'Conserves, Pâtes', customerName: 'Mini Market Samir', paymentMethod: 'cash', notes: '' },
  { id: '4', salesmanId: '2', date: yesterday, amount: 55000, paidAmount: 55000, unpaidAmount: 0, products: 'Huile, Sucre, Café', customerName: 'Restaurant Le Délice', paymentMethod: 'check', notes: 'Chèque n°12345' },
  { id: '5', salesmanId: '3', date: yesterday, amount: 18000, paidAmount: 18000, unpaidAmount: 0, products: 'Jus, Eau minérale', customerName: 'Café Central', paymentMethod: 'cash', notes: '' },
  { id: '6', salesmanId: '1', date: twoDaysAgo, amount: 67000, paidAmount: 67000, unpaidAmount: 0, products: 'Farine, Semoule, Huile', customerName: 'Boulangerie El Nour', paymentMethod: 'cash', notes: 'Grande commande' },
  { id: '7', salesmanId: '3', date: twoDaysAgo, amount: 41000, paidAmount: 0, unpaidAmount: 41000, products: 'Produits laitiers', customerName: 'Supermarché Al Waha', paymentMethod: 'credit', notes: '' },
];

const initialDebts: CustomerDebt[] = [
  { id: '1', salesmanId: '1', customerName: 'Superette Amine', amount: 32000, amountPaid: 10000, description: 'Commande produits laitiers', date: today, dueDate: '2025-02-15', status: 'partial' },
  { id: '2', salesmanId: '2', customerName: 'Restaurant Le Délice', amount: 55000, amountPaid: 0, description: 'Commande huile et sucre', date: yesterday, dueDate: '2025-02-20', status: 'pending' },
  { id: '3', salesmanId: '3', customerName: 'Supermarché Al Waha', amount: 41000, amountPaid: 41000, description: 'Produits laitiers', date: twoDaysAgo, dueDate: '2025-01-30', status: 'paid' },
  { id: '4', salesmanId: '1', customerName: 'Boulangerie El Nour', amount: 25000, amountPaid: 0, description: 'Farine et semoule', date: twoDaysAgo, dueDate: '2025-03-01', status: 'pending' },
];

const initialPayments: Payment[] = [
  { id: 'p1', debtId: '1', amount: 10000, date: today, note: 'Premier versement' },
  { id: 'p2', debtId: '3', amount: 20000, date: twoDaysAgo, note: 'Premier versement' },
  { id: 'p3', debtId: '3', amount: 21000, date: yesterday, note: 'Solde final' },
];

const initialProducts: Product[] = [
  { id: 'pr1', name: 'Huile de table 5L', category: 'Huiles', price: 850, unit: 'bidon', stock: 150, minStock: 30 },
  { id: 'pr2', name: 'Farine 25kg', category: 'Farines', price: 1200, unit: 'sac', stock: 80, minStock: 20 },
  { id: 'pr3', name: 'Sucre 50kg', category: 'Sucres', price: 3500, unit: 'sac', stock: 45, minStock: 15 },
  { id: 'pr4', name: 'Lait UHT 1L', category: 'Produits laitiers', price: 130, unit: 'pack 12', stock: 200, minStock: 50 },
  { id: 'pr5', name: 'Café moulu 250g', category: 'Boissons', price: 350, unit: 'paquet', stock: 300, minStock: 60 },
  { id: 'pr6', name: 'Pâtes 500g', category: 'Pâtes & Semoule', price: 80, unit: 'paquet', stock: 500, minStock: 100 },
  { id: 'pr7', name: 'Semoule 25kg', category: 'Pâtes & Semoule', price: 2200, unit: 'sac', stock: 60, minStock: 15 },
  { id: 'pr8', name: 'Beurre 200g', category: 'Produits laitiers', price: 280, unit: 'pièce', stock: 100, minStock: 25 },
  { id: 'pr9', name: 'Eau minérale 1.5L', category: 'Boissons', price: 40, unit: 'pack 6', stock: 400, minStock: 80 },
  { id: 'pr10', name: 'Concentré de tomate 800g', category: 'Conserves', price: 180, unit: 'boîte', stock: 250, minStock: 50 },
];

const initialTargets: SalesTarget[] = [
  { id: 't1', salesmanId: '1', month: new Date().getMonth(), year: new Date().getFullYear(), targetAmount: 500000 },
  { id: 't2', salesmanId: '2', month: new Date().getMonth(), year: new Date().getFullYear(), targetAmount: 400000 },
  { id: 't3', salesmanId: '3', month: new Date().getMonth(), year: new Date().getFullYear(), targetAmount: 350000 },
];

const COMMISSION_RATE = 0.05; // 5% commission

// ==================== HELPER ====================
function uid(): string {
  return Date.now().toString(36) + Math.random().toString(36).slice(2, 9);
}

function fmt(n: number): string {
  return n.toLocaleString('fr-FR') + ' DA';
}

const MONTHS = ['Janvier','Février','Mars','Avril','Mai','Juin','Juillet','Août','Septembre','Octobre','Novembre','Décembre'];

// ==================== LOCAL STORAGE ====================
const STORAGE_PREFIX = 'gvm_';

function saveToStorage<T>(key: string, data: T): void {
  try {
    localStorage.setItem(STORAGE_PREFIX + key, JSON.stringify(data));
  } catch (e) {
    console.warn('Erreur sauvegarde localStorage:', e);
  }
}

function loadFromStorage<T>(key: string, fallback: T): T {
  try {
    const stored = localStorage.getItem(STORAGE_PREFIX + key);
    if (stored !== null) {
      return JSON.parse(stored) as T;
    }
  } catch (e) {
    console.warn('Erreur lecture localStorage:', e);
  }
  return fallback;
}

function isFirstLaunch(): boolean {
  return localStorage.getItem(STORAGE_PREFIX + 'initialized') === null;
}

function markInitialized(): void {
  localStorage.setItem(STORAGE_PREFIX + 'initialized', 'true');
}

// ==================== ICONS ====================
function IconPlus() {
  return <svg className="w-5 h-5" fill="none" stroke="currentColor" viewBox="0 0 24 24"><path strokeLinecap="round" strokeLinejoin="round" strokeWidth={2} d="M12 4v16m8-8H4"/></svg>;
}
function IconEdit() {
  return <svg className="w-4 h-4" fill="none" stroke="currentColor" viewBox="0 0 24 24"><path strokeLinecap="round" strokeLinejoin="round" strokeWidth={2} d="M11 5H6a2 2 0 00-2 2v11a2 2 0 002 2h11a2 2 0 002-2v-5m-1.414-9.414a2 2 0 112.828 2.828L11.828 15H9v-2.828l8.586-8.586z"/></svg>;
}
function IconTrash() {
  return <svg className="w-4 h-4" fill="none" stroke="currentColor" viewBox="0 0 24 24"><path strokeLinecap="round" strokeLinejoin="round" strokeWidth={2} d="M19 7l-.867 12.142A2 2 0 0116.138 21H7.862a2 2 0 01-1.995-1.858L5 7m5 4v6m4-6v6m1-10V4a1 1 0 00-1-1h-4a1 1 0 00-1 1v3M4 7h16"/></svg>;
}
function IconFilter() {
  return <svg className="w-5 h-5" fill="none" stroke="currentColor" viewBox="0 0 24 24"><path strokeLinecap="round" strokeLinejoin="round" strokeWidth={2} d="M3 4a1 1 0 011-1h16a1 1 0 011 1v2.586a1 1 0 01-.293.707l-6.414 6.414a1 1 0 00-.293.707V17l-4 4v-6.586a1 1 0 00-.293-.707L3.293 7.293A1 1 0 013 6.586V4z"/></svg>;
}
function IconX() {
  return <svg className="w-5 h-5" fill="none" stroke="currentColor" viewBox="0 0 24 24"><path strokeLinecap="round" strokeLinejoin="round" strokeWidth={2} d="M6 18L18 6M6 6l12 12"/></svg>;
}
function IconDashboard() {
  return <svg className="w-5 h-5" fill="none" stroke="currentColor" viewBox="0 0 24 24"><path strokeLinecap="round" strokeLinejoin="round" strokeWidth={2} d="M4 6a2 2 0 012-2h2a2 2 0 012 2v2a2 2 0 01-2 2H6a2 2 0 01-2-2V6zm10 0a2 2 0 012-2h2a2 2 0 012 2v2a2 2 0 01-2 2h-2a2 2 0 01-2-2V6zM4 16a2 2 0 012-2h2a2 2 0 012 2v2a2 2 0 01-2 2H6a2 2 0 01-2-2v-2zm10 0a2 2 0 012-2h2a2 2 0 012 2v2a2 2 0 01-2 2h-2a2 2 0 01-2-2v-2z"/></svg>;
}
function IconUsers() {
  return <svg className="w-5 h-5" fill="none" stroke="currentColor" viewBox="0 0 24 24"><path strokeLinecap="round" strokeLinejoin="round" strokeWidth={2} d="M12 4.354a4 4 0 110 5.292M15 21H3v-1a6 6 0 0112 0v1zm0 0h6v-1a6 6 0 00-9-5.197m13.5-9a2.5 2.5 0 11-5 0 2.5 2.5 0 015 0z"/></svg>;
}
function IconCart() {
  return <svg className="w-5 h-5" fill="none" stroke="currentColor" viewBox="0 0 24 24"><path strokeLinecap="round" strokeLinejoin="round" strokeWidth={2} d="M3 3h2l.4 2M7 13h10l4-8H5.4M7 13L5.4 5M7 13l-2.293 2.293c-.63.63-.184 1.707.707 1.707H17m0 0a2 2 0 100 4 2 2 0 000-4zm-8 2a2 2 0 100 4 2 2 0 000-4z"/></svg>;
}
function IconDebt() {
  return <svg className="w-5 h-5" fill="none" stroke="currentColor" viewBox="0 0 24 24"><path strokeLinecap="round" strokeLinejoin="round" strokeWidth={2} d="M17 9V7a2 2 0 00-2-2H5a2 2 0 00-2 2v6a2 2 0 002 2h2m2 4h10a2 2 0 002-2v-6a2 2 0 00-2-2H9a2 2 0 00-2 2v6a2 2 0 002 2zm7-5a2 2 0 11-4 0 2 2 0 014 0z"/></svg>;
}
function IconWarning() {
  return <svg className="w-12 h-12 text-red-500 mx-auto" fill="none" stroke="currentColor" viewBox="0 0 24 24"><path strokeLinecap="round" strokeLinejoin="round" strokeWidth={2} d="M12 9v2m0 4h.01m-6.938 4h13.856c1.54 0 2.502-1.667 1.732-2.5L13.732 4c-.77-.833-1.964-.833-2.732 0L4.082 16.5c-.77.833.192 2.5 1.732 2.5z"/></svg>;
}
function IconMoney() {
  return <svg className="w-4 h-4" fill="none" stroke="currentColor" viewBox="0 0 24 24"><path strokeLinecap="round" strokeLinejoin="round" strokeWidth={2} d="M12 8c-1.657 0-3 .895-3 2s1.343 2 3 2 3 .895 3 2-1.343 2-3 2m0-8c1.11 0 2.08.402 2.599 1M12 8V7m0 1v8m0 0v1m0-1c-1.11 0-2.08-.402-2.599-1M21 12a9 9 0 11-18 0 9 9 0 0118 0z"/></svg>;
}
function IconHistory() {
  return <svg className="w-4 h-4" fill="none" stroke="currentColor" viewBox="0 0 24 24"><path strokeLinecap="round" strokeLinejoin="round" strokeWidth={2} d="M12 8v4l3 3m6-3a9 9 0 11-18 0 9 9 0 0118 0z"/></svg>;
}
function IconDownload() {
  return <svg className="w-5 h-5" fill="none" stroke="currentColor" viewBox="0 0 24 24"><path strokeLinecap="round" strokeLinejoin="round" strokeWidth={2} d="M4 16v1a3 3 0 003 3h10a3 3 0 003-3v-1m-4-4l-4 4m0 0l-4-4m4 4V4"/></svg>;
}
function IconExport() {
  return <svg className="w-5 h-5" fill="none" stroke="currentColor" viewBox="0 0 24 24"><path strokeLinecap="round" strokeLinejoin="round" strokeWidth={2} d="M8 7H5a2 2 0 00-2 2v9a2 2 0 002 2h14a2 2 0 002-2V9a2 2 0 00-2-2h-3m-1 4l-3 3m0 0l-3-3m3 3V4"/></svg>;
}

// ==================== MAIN APP ====================
export function App() {
  // --- PWA Install State ---
  const [canInstall, setCanInstall] = useState(false);
  const [isInstalled, setIsInstalled] = useState(false);
  const [showInstallBanner, setShowInstallBanner] = useState(true);

  useEffect(() => {
    // Check if already installed
    if (window.matchMedia('(display-mode: standalone)').matches) {
      setIsInstalled(true);
    }

    const handler = (e: Event) => {
      e.preventDefault();
      deferredPrompt = e;
      setCanInstall(true);
    };

    window.addEventListener('beforeinstallprompt', handler);

    window.addEventListener('appinstalled', () => {
      setIsInstalled(true);
      setCanInstall(false);
      deferredPrompt = null;
    });

    return () => window.removeEventListener('beforeinstallprompt', handler);
  }, []);

  const handleInstallClick = async () => {
    if (!deferredPrompt) return;
    deferredPrompt.prompt();
    const result = await deferredPrompt.userChoice;
    if (result.outcome === 'accepted') {
      setCanInstall(false);
      deferredPrompt = null;
    }
  };

  // --- Core State (with localStorage persistence) ---
  const [activeTab, setActiveTab] = useState<TabType>('dashboard');
  const [salesmen, setSalesmen] = useState<Salesman[]>(() => {
    if (isFirstLaunch()) {
      markInitialized();
      saveToStorage('salesmen', initialSalesmen);
      saveToStorage('sales', initialSales);
      saveToStorage('debts', initialDebts);
      saveToStorage('payments', initialPayments);
      return initialSalesmen;
    }
    return loadFromStorage<Salesman[]>('salesmen', initialSalesmen);
  });
  const [sales, setSales] = useState<Sale[]>(() => loadFromStorage<Sale[]>('sales', initialSales));
  const [debts, setDebts] = useState<CustomerDebt[]>(() => loadFromStorage<CustomerDebt[]>('debts', initialDebts));
  const [payments, setPayments] = useState<Payment[]>(() => loadFromStorage<Payment[]>('payments', initialPayments));
  const [products, setProducts] = useState<Product[]>(() => loadFromStorage<Product[]>('products', initialProducts));
  const [targets, setTargets] = useState<SalesTarget[]>(() => loadFromStorage<SalesTarget[]>('targets', initialTargets));

  // --- Dark Mode & Search ---
  const [darkMode, setDarkMode] = useState(() => loadFromStorage<boolean>('darkMode', false));
  const [searchQuery, setSearchQuery] = useState('');
  const [showSearch, setShowSearch] = useState(false);

  // --- Auto-save to localStorage ---
  useEffect(() => { saveToStorage('salesmen', salesmen); }, [salesmen]);
  useEffect(() => { saveToStorage('sales', sales); }, [sales]);
  useEffect(() => { saveToStorage('debts', debts); }, [debts]);
  useEffect(() => { saveToStorage('payments', payments); }, [payments]);
  useEffect(() => { saveToStorage('products', products); }, [products]);
  useEffect(() => { saveToStorage('targets', targets); }, [targets]);
  useEffect(() => { saveToStorage('darkMode', darkMode); }, [darkMode]);

  // --- Modal State ---
  const [modal, setModal] = useState<ModalType>('none');
  const [deleteTargetId, setDeleteTargetId] = useState('');

  // --- Form State: Salesman ---
  const emptySalesman: Salesman = { id: '', name: '', phone: '', email: '', zone: '' };
  const [salesmanForm, setSalesmanForm] = useState<Salesman>(emptySalesman);

  // --- Form State: Sale ---
  const emptySale: Sale = { id: '', salesmanId: '', date: today, amount: 0, paidAmount: 0, unpaidAmount: 0, products: '', customerName: '', paymentMethod: 'cash', notes: '' };
  const [saleForm, setSaleForm] = useState<Sale>(emptySale);

  // --- Form State: Debt ---
  const emptyDebt: CustomerDebt = { id: '', salesmanId: '', customerName: '', amount: 0, amountPaid: 0, description: '', date: today, dueDate: '', status: 'pending' };
  const [debtForm, setDebtForm] = useState<CustomerDebt>(emptyDebt);

  // --- Form State: Product ---
  const emptyProduct: Product = { id: '', name: '', category: '', price: 0, unit: '', stock: 0, minStock: 0 };
  const [productForm, setProductForm] = useState<Product>(emptyProduct);
  const [productFilterCategory, setProductFilterCategory] = useState('');

  // --- Form State: Target ---
  const emptyTarget: SalesTarget = { id: '', salesmanId: '', month: new Date().getMonth(), year: new Date().getFullYear(), targetAmount: 0 };
  const [targetForm, setTargetForm] = useState<SalesTarget>(emptyTarget);

  // --- Payment Form State ---
  const [payDebtTarget, setPayDebtTarget] = useState<CustomerDebt | null>(null);
  const [paymentAmount, setPaymentAmount] = useState<number>(0);
  const [paymentDate, setPaymentDate] = useState<string>(today);
  const [paymentNote, setPaymentNote] = useState<string>('');

  // --- Payment History Target ---
  const [historyDebtTarget, setHistoryDebtTarget] = useState<CustomerDebt | null>(null);

  // --- Filter State ---
  const [filterSalesmanId, setFilterSalesmanId] = useState('');
  const [filterDate, setFilterDate] = useState('');
  const [filterMonth, setFilterMonth] = useState('');
  const [filterYear, setFilterYear] = useState('');
  const [debtFilterSalesmanId, setDebtFilterSalesmanId] = useState('');
  const [debtFilterStatus, setDebtFilterStatus] = useState('');

  // --- Dashboard Filter State ---
  const [dashFilterSalesmanId, setDashFilterSalesmanId] = useState('');
  const [dashFilterDate, setDashFilterDate] = useState('');
  const [dashFilterMonth, setDashFilterMonth] = useState((new Date().getMonth() + 1).toString());
  const [dashFilterYear, setDashFilterYear] = useState(new Date().getFullYear().toString());

  // --- Computed ---
  const getSalesmanName = useCallback((id: string) => {
    return salesmen.find(s => s.id === id)?.name || 'N/A';
  }, [salesmen]);

  const filteredSales = useMemo(() => {
    return sales.filter(s => {
      if (filterSalesmanId && s.salesmanId !== filterSalesmanId) return false;
      if (filterDate && s.date !== filterDate) return false;
      if (filterMonth || filterYear) {
        const d = new Date(s.date);
        if (filterMonth && (d.getMonth() + 1).toString() !== filterMonth) return false;
        if (filterYear && d.getFullYear().toString() !== filterYear) return false;
      }
      return true;
    });
  }, [sales, filterSalesmanId, filterDate, filterMonth, filterYear]);

  const filteredDebts = useMemo(() => {
    return debts.filter(d => {
      if (debtFilterSalesmanId && d.salesmanId !== debtFilterSalesmanId) return false;
      if (debtFilterStatus && d.status !== debtFilterStatus) return false;
      return true;
    });
  }, [debts, debtFilterSalesmanId, debtFilterStatus]);

  const filteredSalesTotal = useMemo(() => filteredSales.reduce((a, v) => a + v.amount, 0), [filteredSales]);

  const salesPerSalesman = useMemo(() => {
    const map: Record<string, number> = {};
    for (const s of sales) {
      map[s.salesmanId] = (map[s.salesmanId] || 0) + s.amount;
    }
    return map;
  }, [sales]);

  const debtsPerSalesman = useMemo(() => {
    const map: Record<string, number> = {};
    for (const d of debts) {
      if (d.status !== 'paid') {
        map[d.salesmanId] = (map[d.salesmanId] || 0) + (d.amount - d.amountPaid);
      }
    }
    return map;
  }, [debts]);

  const availableYears = useMemo(() => {
    const years = new Set(sales.map(s => new Date(s.date).getFullYear().toString()));
    years.add(new Date().getFullYear().toString());
    return Array.from(years).sort().reverse();
  }, [sales]);

  // --- Dashboard Filtered Data ---
  const dashFilteredSales = useMemo(() => {
    return sales.filter(s => {
      if (dashFilterSalesmanId && s.salesmanId !== dashFilterSalesmanId) return false;
      if (dashFilterDate && s.date !== dashFilterDate) return false;
      if (!dashFilterDate) {
        const d = new Date(s.date);
        if (dashFilterMonth && (d.getMonth() + 1).toString() !== dashFilterMonth) return false;
        if (dashFilterYear && d.getFullYear().toString() !== dashFilterYear) return false;
      }
      return true;
    });
  }, [sales, dashFilterSalesmanId, dashFilterDate, dashFilterMonth, dashFilterYear]);

  const dashFilteredDebts = useMemo(() => {
    return debts.filter(d => {
      if (dashFilterSalesmanId && d.salesmanId !== dashFilterSalesmanId) return false;
      if (dashFilterDate && d.date !== dashFilterDate) return false;
      if (!dashFilterDate) {
        const dt = new Date(d.date);
        if (dashFilterMonth && (dt.getMonth() + 1).toString() !== dashFilterMonth) return false;
        if (dashFilterYear && dt.getFullYear().toString() !== dashFilterYear) return false;
      }
      return true;
    });
  }, [debts, dashFilterSalesmanId, dashFilterDate, dashFilterMonth, dashFilterYear]);

  const dashTotalSales = useMemo(() => dashFilteredSales.reduce((a, v) => a + v.amount, 0), [dashFilteredSales]);
  const dashCashSales = useMemo(() => dashFilteredSales.filter(s => s.paymentMethod === 'cash').reduce((a, v) => a + v.amount, 0), [dashFilteredSales]);
  const dashCreditSales = useMemo(() => dashFilteredSales.filter(s => s.paymentMethod === 'credit').reduce((a, v) => a + v.amount, 0), [dashFilteredSales]);
  const dashCheckSales = useMemo(() => dashFilteredSales.filter(s => s.paymentMethod === 'check').reduce((a, v) => a + v.amount, 0), [dashFilteredSales]);
  const dashPendingDebts = useMemo(() => dashFilteredDebts.filter(d => d.status !== 'paid').reduce((a, d) => a + (d.amount - d.amountPaid), 0), [dashFilteredDebts]);
  const dashCollected = useMemo(() => dashFilteredDebts.reduce((a, d) => a + d.amountPaid, 0), [dashFilteredDebts]);

  const dashSalesPerSalesman = useMemo(() => {
    const map: Record<string, number> = {};
    for (const s of dashFilteredSales) {
      map[s.salesmanId] = (map[s.salesmanId] || 0) + s.amount;
    }
    return map;
  }, [dashFilteredSales]);

  const dashDebtsPerSalesman = useMemo(() => {
    const map: Record<string, number> = {};
    for (const d of dashFilteredDebts) {
      if (d.status !== 'paid') {
        map[d.salesmanId] = (map[d.salesmanId] || 0) + (d.amount - d.amountPaid);
      }
    }
    return map;
  }, [dashFilteredDebts]);

  const dashSalesCountPerSalesman = useMemo(() => {
    const map: Record<string, number> = {};
    for (const s of dashFilteredSales) {
      map[s.salesmanId] = (map[s.salesmanId] || 0) + 1;
    }
    return map;
  }, [dashFilteredSales]);

  const dashFilterLabel = useMemo(() => {
    if (dashFilterDate) return `Jour: ${new Date(dashFilterDate).toLocaleDateString('fr-FR')}`;
    const parts: string[] = [];
    if (dashFilterMonth) parts.push(MONTHS[parseInt(dashFilterMonth) - 1]);
    if (dashFilterYear) parts.push(dashFilterYear);
    return parts.length > 0 ? parts.join(' ') : 'Toutes les périodes';
  }, [dashFilterDate, dashFilterMonth, dashFilterYear]);

  const resetDashFilters = () => {
    setDashFilterSalesmanId('');
    setDashFilterDate('');
    setDashFilterMonth('');
    setDashFilterYear('');
  };

  // --- Get payments for a specific debt ---
  const getDebtPayments = useCallback((debtId: string) => {
    return payments.filter(p => p.debtId === debtId).sort((a, b) => new Date(b.date).getTime() - new Date(a.date).getTime());
  }, [payments]);

  // --- CRUD: Salesmen ---
  const handleAddSalesman = () => {
    if (!salesmanForm.name.trim() || !salesmanForm.phone.trim()) return;
    setSalesmen(prev => [...prev, { ...salesmanForm, id: uid() }]);
    setSalesmanForm(emptySalesman);
    setModal('none');
  };
  const handleEditSalesman = () => {
    if (!salesmanForm.name.trim() || !salesmanForm.phone.trim()) return;
    setSalesmen(prev => prev.map(s => s.id === salesmanForm.id ? salesmanForm : s));
    setSalesmanForm(emptySalesman);
    setModal('none');
  };
  const handleDeleteSalesman = () => {
    setSalesmen(prev => prev.filter(s => s.id !== deleteTargetId));
    setSales(prev => prev.filter(s => s.salesmanId !== deleteTargetId));
    setDebts(prev => prev.filter(d => d.salesmanId !== deleteTargetId));
    setDeleteTargetId('');
    setModal('none');
  };

  // --- CRUD: Sales ---
  const handleAddSale = () => {
    if (!saleForm.salesmanId || !saleForm.customerName.trim()) return;
    const totalAmount = (saleForm.paidAmount || 0) + (saleForm.unpaidAmount || 0);
    if (totalAmount <= 0) return;
    const newSale: Sale = { ...saleForm, id: uid(), amount: totalAmount };
    setSales(prev => [...prev, newSale]);

    // Auto-create debt if there is an unpaid amount
    if (saleForm.unpaidAmount > 0) {
      const dueDate = new Date();
      dueDate.setDate(dueDate.getDate() + 30); // Default: 30 days
      const newDebt: CustomerDebt = {
        id: uid(),
        salesmanId: saleForm.salesmanId,
        customerName: saleForm.customerName,
        amount: saleForm.unpaidAmount,
        amountPaid: 0,
        description: `Vente: ${saleForm.products || 'Produits divers'}`,
        date: saleForm.date,
        dueDate: dueDate.toISOString().split('T')[0],
        status: 'pending',
      };
      setDebts(prev => [...prev, newDebt]);
    }

    setSaleForm(emptySale);
    setModal('none');
  };
  const handleEditSale = () => {
    if (!saleForm.salesmanId || !saleForm.customerName.trim()) return;
    const totalAmount = (saleForm.paidAmount || 0) + (saleForm.unpaidAmount || 0);
    if (totalAmount <= 0) return;
    setSales(prev => prev.map(s => s.id === saleForm.id ? { ...saleForm, amount: totalAmount } : s));
    setSaleForm(emptySale);
    setModal('none');
  };
  const handleDeleteSale = () => {
    setSales(prev => prev.filter(s => s.id !== deleteTargetId));
    setDeleteTargetId('');
    setModal('none');
  };

  // --- CRUD: Debts ---
  const handleAddDebt = () => {
    if (!debtForm.salesmanId || !debtForm.customerName.trim() || debtForm.amount <= 0) return;
    const status: CustomerDebt['status'] = debtForm.amountPaid >= debtForm.amount ? 'paid' : debtForm.amountPaid > 0 ? 'partial' : 'pending';
    const newDebtId = uid();
    setDebts(prev => [...prev, { ...debtForm, id: newDebtId, status }]);
    // If there's an initial payment, record it
    if (debtForm.amountPaid > 0) {
      setPayments(prev => [...prev, { id: uid(), debtId: newDebtId, amount: debtForm.amountPaid, date: debtForm.date, note: 'Versement initial' }]);
    }
    setDebtForm(emptyDebt);
    setModal('none');
  };
  const handleEditDebt = () => {
    if (!debtForm.salesmanId || !debtForm.customerName.trim() || debtForm.amount <= 0) return;
    const status: CustomerDebt['status'] = debtForm.amountPaid >= debtForm.amount ? 'paid' : debtForm.amountPaid > 0 ? 'partial' : 'pending';
    setDebts(prev => prev.map(d => d.id === debtForm.id ? { ...debtForm, status } : d));
    setDebtForm(emptyDebt);
    setModal('none');
  };
  const handleDeleteDebt = () => {
    setDebts(prev => prev.filter(d => d.id !== deleteTargetId));
    setPayments(prev => prev.filter(p => p.debtId !== deleteTargetId));
    setDeleteTargetId('');
    setModal('none');
  };

  // --- Payment ---
  const handlePayDebt = () => {
    if (!payDebtTarget || paymentAmount <= 0) return;
    const remaining = payDebtTarget.amount - payDebtTarget.amountPaid;
    const actualPayment = Math.min(paymentAmount, remaining);
    if (actualPayment <= 0) return;

    const newAmountPaid = payDebtTarget.amountPaid + actualPayment;
    const newStatus: CustomerDebt['status'] = newAmountPaid >= payDebtTarget.amount ? 'paid' : 'partial';

    // Update debt
    setDebts(prev => prev.map(d =>
      d.id === payDebtTarget.id
        ? { ...d, amountPaid: newAmountPaid, status: newStatus }
        : d
    ));

    // Record payment
    setPayments(prev => [...prev, {
      id: uid(),
      debtId: payDebtTarget.id,
      amount: actualPayment,
      date: paymentDate,
      note: paymentNote || 'Versement'
    }]);

    // Reset
    setPayDebtTarget(null);
    setPaymentAmount(0);
    setPaymentDate(today);
    setPaymentNote('');
    setModal('none');
  };

  const openPayModal = (debt: CustomerDebt) => {
    setPayDebtTarget(debt);
    setPaymentAmount(0);
    setPaymentDate(today);
    setPaymentNote('');
    setModal('payDebt');
  };

  const openHistoryModal = (debt: CustomerDebt) => {
    setHistoryDebtTarget(debt);
    setModal('paymentHistory');
  };

  // --- CRUD: Products ---
  const handleAddProduct = () => {
    if (!productForm.name.trim() || productForm.price <= 0) return;
    setProducts(prev => [...prev, { ...productForm, id: uid() }]);
    setProductForm(emptyProduct);
    setModal('none');
  };
  const handleEditProduct = () => {
    if (!productForm.name.trim() || productForm.price <= 0) return;
    setProducts(prev => prev.map(p => p.id === productForm.id ? productForm : p));
    setProductForm(emptyProduct);
    setModal('none');
  };
  const handleDeleteProduct = () => {
    setProducts(prev => prev.filter(p => p.id !== deleteTargetId));
    setDeleteTargetId('');
    setModal('none');
  };

  // --- CRUD: Targets ---
  const handleAddTarget = () => {
    if (!targetForm.salesmanId || targetForm.targetAmount <= 0) return;
    setTargets(prev => [...prev, { ...targetForm, id: uid() }]);
    setTargetForm(emptyTarget);
    setModal('none');
  };
  const handleEditTarget = () => {
    if (!targetForm.salesmanId || targetForm.targetAmount <= 0) return;
    setTargets(prev => prev.map(t => t.id === targetForm.id ? targetForm : t));
    setTargetForm(emptyTarget);
    setModal('none');
  };
  const handleDeleteTarget = () => {
    setTargets(prev => prev.filter(t => t.id !== deleteTargetId));
    setDeleteTargetId('');
    setModal('none');
  };

  // --- Products Computed ---
  const productCategories = useMemo(() => [...new Set(products.map(p => p.category))].sort(), [products]);
  const filteredProducts = useMemo(() => {
    let result = products;
    if (productFilterCategory) result = result.filter(p => p.category === productFilterCategory);
    if (searchQuery) result = result.filter(p => p.name.toLowerCase().includes(searchQuery.toLowerCase()));
    return result;
  }, [products, productFilterCategory, searchQuery]);
  const lowStockProducts = useMemo(() => products.filter(p => p.stock <= p.minStock), [products]);

  // --- Targets Computed ---
  const getTargetProgress = useCallback((target: SalesTarget) => {
    const monthSales = sales.filter(s => {
      const d = new Date(s.date);
      return s.salesmanId === target.salesmanId && d.getMonth() === target.month && d.getFullYear() === target.year;
    });
    return monthSales.reduce((a, s) => a + s.amount, 0);
  }, [sales]);

  // --- Commissions ---
  const getCommission = useCallback((salesmanId: string) => {
    const total = sales.filter(s => s.salesmanId === salesmanId).reduce((a, s) => a + s.paidAmount, 0);
    return total * COMMISSION_RATE;
  }, [sales]);

  // --- Search Results ---
  const searchResults = useMemo(() => {
    if (!searchQuery.trim()) return { salesmen: [], sales: [], debts: [], products: [] };
    const q = searchQuery.toLowerCase();
    return {
      salesmen: salesmen.filter(s => s.name.toLowerCase().includes(q) || s.phone.includes(q) || s.zone.toLowerCase().includes(q)),
      sales: sales.filter(s => s.customerName.toLowerCase().includes(q) || s.products.toLowerCase().includes(q) || getSalesmanName(s.salesmanId).toLowerCase().includes(q)),
      debts: debts.filter(d => d.customerName.toLowerCase().includes(q) || d.description.toLowerCase().includes(q)),
      products: products.filter(p => p.name.toLowerCase().includes(q) || p.category.toLowerCase().includes(q)),
    };
  }, [searchQuery, salesmen, sales, debts, products, getSalesmanName]);

  const searchResultsCount = useMemo(() => {
    return searchResults.salesmen.length + searchResults.sales.length + searchResults.debts.length + searchResults.products.length;
  }, [searchResults]);

  // --- Invoice Generation ---
  const generateInvoice = (sale: Sale) => {
    const salesman = salesmen.find(s => s.id === sale.salesmanId);
    const invoiceNum = `FAC-${sale.date.replace(/-/g, '')}-${sale.id.slice(-4).toUpperCase()}`;
    const html = `<!DOCTYPE html><html lang="fr"><head><meta charset="UTF-8"><title>Facture ${invoiceNum}</title>
<style>*{margin:0;padding:0;box-sizing:border-box}body{font-family:'Segoe UI',Arial,sans-serif;padding:20px;color:#333;font-size:13px;background:#f8fafc}
.invoice{max-width:600px;margin:0 auto;background:white;padding:30px;border-radius:16px;box-shadow:0 4px 20px rgba(0,0,0,0.1)}
.header{display:flex;justify-content:space-between;align-items:flex-start;border-bottom:3px solid #1e40af;padding-bottom:15px;margin-bottom:20px}
.logo{font-size:24px;font-weight:900;color:#1e40af}.logo-sub{font-size:11px;color:#64748b}
.inv-info{text-align:right}.inv-num{font-size:18px;font-weight:900;color:#1e40af}
.parties{display:grid;grid-template-columns:1fr 1fr;gap:20px;margin-bottom:20px}
.party{padding:12px;border-radius:10px;font-size:12px}.from{background:#eff6ff;border:1px solid #bfdbfe}.to{background:#f0fdf4;border:1px solid #bbf7d0}
.party-title{font-weight:800;font-size:13px;margin-bottom:5px}
table{width:100%;border-collapse:collapse;margin-bottom:20px}th{background:#1e40af;color:white;padding:10px;text-align:left;font-size:12px}
td{padding:8px 10px;border-bottom:1px solid #e2e8f0;font-size:12px}.total-row{background:#f0fdf4;font-weight:bold}
.grand-total{background:linear-gradient(135deg,#1e40af,#4338ca);color:white;border-radius:12px;padding:20px;text-align:center;margin:20px 0}
.grand-total .amount{font-size:28px;font-weight:900}.grand-total .label{font-size:12px;opacity:0.8}
.payment-info{display:grid;grid-template-columns:1fr 1fr 1fr;gap:10px;margin-bottom:15px}
.pay-box{text-align:center;padding:10px;border-radius:10px;border:1px solid #e2e8f0}
.pay-box .val{font-size:16px;font-weight:800}.pay-box .lbl{font-size:10px;color:#64748b}
.footer{text-align:center;font-size:10px;color:#94a3b8;border-top:2px solid #e2e8f0;padding-top:15px;margin-top:20px}
.stamp{display:inline-block;border:3px solid;padding:8px 25px;border-radius:8px;font-weight:900;font-size:14px;transform:rotate(-5deg);margin-top:10px}
.stamp-paid{border-color:#059669;color:#059669}.stamp-credit{border-color:#d97706;color:#d97706}
.sig{display:grid;grid-template-columns:1fr 1fr;gap:20px;margin-top:20px}
.sig-box{text-align:center;padding-top:40px;border-top:2px dashed #cbd5e1;font-size:11px;color:#64748b}
.print-btn{display:block;margin:0 auto 20px;padding:14px 40px;background:#1e40af;color:white;border:none;border-radius:12px;font-size:16px;font-weight:bold;cursor:pointer}
@media print{.print-btn{display:none!important}body{padding:0;background:white}.invoice{box-shadow:none;padding:15px}}
</style></head><body>
<button class="print-btn" onclick="window.print()">📄 Enregistrer en PDF / Imprimer</button>
<div class="invoice">
<div class="header"><div><div class="logo">🚚 GVM Distribution</div><div class="logo-sub">Gestion des Vendeurs Mobiles<br>Distribution de Produits Alimentaires</div></div>
<div class="inv-info"><div class="inv-num">${invoiceNum}</div><div style="color:#64748b;font-size:11px">Date: ${new Date(sale.date).toLocaleDateString('fr-FR',{weekday:'long',year:'numeric',month:'long',day:'numeric'})}</div></div></div>
<div class="parties"><div class="party from"><div class="party-title">🏢 Vendeur</div><p><strong>${salesman?.name || 'N/A'}</strong></p><p>📱 ${salesman?.phone || ''}</p><p>📍 ${salesman?.zone || ''}</p><p>📧 ${salesman?.email || ''}</p></div>
<div class="party to"><div class="party-title">🏪 Client</div><p><strong>${sale.customerName}</strong></p><p>📅 ${new Date(sale.date).toLocaleDateString('fr-FR')}</p></div></div>
<table><thead><tr><th>Produits</th><th style="text-align:center">Mode</th><th style="text-align:right">Montant</th></tr></thead>
<tbody><tr><td>${sale.products || 'Produits divers'}</td><td style="text-align:center">${sale.paymentMethod==='cash'?'💵 Espèces':sale.paymentMethod==='credit'?'📝 Crédit':'🏦 Chèque'}</td><td style="text-align:right;font-weight:bold">${fmt(sale.amount)}</td></tr></tbody></table>
<div class="payment-info"><div class="pay-box" style="background:#f0fdf4"><div class="val" style="color:#059669">${fmt(sale.paidAmount||0)}</div><div class="lbl">💵 Montant payé</div></div>
<div class="pay-box" style="background:${(sale.unpaidAmount||0)>0?'#fef2f2':'#f8fafc'}"><div class="val" style="color:${(sale.unpaidAmount||0)>0?'#dc2626':'#94a3b8'}">${fmt(sale.unpaidAmount||0)}</div><div class="lbl">📝 Montant impayé</div></div>
<div class="pay-box" style="background:#eff6ff"><div class="val" style="color:#1e40af">${fmt(sale.amount)}</div><div class="lbl">💰 Total</div></div></div>
<div class="grand-total"><div class="label">MONTANT TOTAL</div><div class="amount">${fmt(sale.amount)}</div></div>
${(sale.unpaidAmount||0)>0?'<div style="text-align:center"><div class="stamp stamp-credit">⚠️ CRÉDIT — RESTE À PAYER: '+fmt(sale.unpaidAmount||0)+'</div></div>':'<div style="text-align:center"><div class="stamp stamp-paid">✅ PAYÉE INTÉGRALEMENT</div></div>'}
${sale.notes?'<p style="margin-top:15px;font-size:11px;color:#64748b">📝 Notes: '+sale.notes+'</p>':''}
<div class="sig"><div class="sig-box">Signature du vendeur</div><div class="sig-box">Signature du client</div></div>
<div class="footer"><p>Facture générée le ${new Date().toLocaleDateString('fr-FR',{weekday:'long',year:'numeric',month:'long',day:'numeric'})} — GVM Distribution</p>
<p style="margin-top:5px">Merci pour votre confiance ! 🙏</p></div></div></body></html>`;
    const w = window.open('', '_blank');
    if (w) { w.document.write(html); w.document.close(); }
  };

  // --- Reset Filters ---
  const resetSaleFilters = () => {
    setFilterSalesmanId('');
    setFilterDate('');
    setFilterMonth('');
    setFilterYear('');
  };
  const resetDebtFilters = () => {
    setDebtFilterSalesmanId('');
    setDebtFilterStatus('');
  };

  // --- Salesman Profile State ---
  const [profileSalesmanId, setProfileSalesmanId] = useState('');

  // --- Cloud Sync State ---
  const [syncCode, setSyncCode] = useState('');
  const [syncImportCode, setSyncImportCode] = useState('');
  const [syncMsg, setSyncMsg] = useState('');

  // --- Overdue Debts Detection ---
  const overdueDebts = useMemo(() => {
    const now = new Date();
    now.setHours(0, 0, 0, 0);
    return debts.filter(d => d.status !== 'paid' && new Date(d.dueDate) < now);
  }, [debts]);

  const soonDueDebts = useMemo(() => {
    const now = new Date();
    now.setHours(0, 0, 0, 0);
    const in7days = new Date(now.getTime() + 7 * 86400000);
    return debts.filter(d => {
      if (d.status === 'paid') return false;
      const due = new Date(d.dueDate);
      return due >= now && due <= in7days;
    });
  }, [debts]);

  const totalOverdueAmount = useMemo(() => overdueDebts.reduce((a, d) => a + (d.amount - d.amountPaid), 0), [overdueDebts]);

  // --- Salesman Profile Data ---
  const profileSalesman = useMemo(() => salesmen.find(s => s.id === profileSalesmanId), [salesmen, profileSalesmanId]);
  const profileSales = useMemo(() => sales.filter(s => s.salesmanId === profileSalesmanId), [sales, profileSalesmanId]);
  const profileDebts = useMemo(() => debts.filter(d => d.salesmanId === profileSalesmanId), [debts, profileSalesmanId]);
  const profileTotalSales = useMemo(() => profileSales.reduce((a, s) => a + s.amount, 0), [profileSales]);
  const profileTotalDebts = useMemo(() => profileDebts.filter(d => d.status !== 'paid').reduce((a, d) => a + (d.amount - d.amountPaid), 0), [profileDebts]);
  const profileCollected = useMemo(() => profileDebts.reduce((a, d) => a + d.amountPaid, 0), [profileDebts]);

  // --- Cloud Sync Functions ---
  const generateSyncCode = useCallback(() => {
    try {
      const data = { v: '1.0', d: { s: salesmen, sa: sales, de: debts, p: payments } };
      const jsonStr = JSON.stringify(data);
      const code = btoa(unescape(encodeURIComponent(jsonStr)));
      setSyncCode(code);
      setSyncMsg('✅ Code de synchronisation généré !');
      setTimeout(() => setSyncMsg(''), 3000);
    } catch {
      setSyncMsg('❌ Erreur lors de la génération du code');
    }
  }, [salesmen, sales, debts, payments]);

  const applySyncCode = useCallback(() => {
    try {
      if (!syncImportCode.trim()) { setSyncMsg('❌ Veuillez coller un code de synchronisation'); return; }
      const jsonStr = decodeURIComponent(escape(atob(syncImportCode.trim())));
      const data = JSON.parse(jsonStr);
      if (data.d && data.d.s && data.d.sa && data.d.de && data.d.p) {
        setSalesmen(data.d.s);
        setSales(data.d.sa);
        setDebts(data.d.de);
        setPayments(data.d.p);
        setSyncImportCode('');
        setSyncMsg('✅ Données synchronisées avec succès ! (' + data.d.s.length + ' vendeurs, ' + data.d.sa.length + ' ventes)');
      } else {
        setSyncMsg('❌ Code invalide');
      }
    } catch {
      setSyncMsg('❌ Code de synchronisation invalide ou corrompu');
    }
    setTimeout(() => setSyncMsg(''), 4000);
  }, [syncImportCode]);

  const openSalesmanProfile = (id: string) => {
    setProfileSalesmanId(id);
    setModal('salesmanProfile');
  };

  // --- Export/Import Functions ---
  const [exportMsg, setExportMsg] = useState('');
  const [importMsg, setImportMsg] = useState('');

  const showExportMsg = (msg: string) => {
    setExportMsg(msg);
    setTimeout(() => setExportMsg(''), 3000);
  };
  const showImportMsg = (msg: string) => {
    setImportMsg(msg);
    setTimeout(() => setImportMsg(''), 4000);
  };

  const downloadFile = async (content: string, filename: string, type: string) => {
    const blob = new Blob(['\uFEFF' + content], { type: type + ';charset=utf-8' });

    // Method 1: Web Share API (best for mobile / PWA / TWA)
    if (navigator.share && navigator.canShare) {
      try {
        const file = new File([blob], filename, { type: type + ';charset=utf-8' });
        if (navigator.canShare({ files: [file] })) {
          await navigator.share({
            files: [file],
            title: filename,
          });
          return;
        }
      } catch (err) {
        if ((err as Error).name === 'AbortError') return;
        console.warn('Share failed, trying other methods:', err);
      }
    }

    // Method 2: Open in new window (works in TWA/APK)
    try {
      const reader = new FileReader();
      reader.onload = () => {
        const dataUrl = reader.result as string;
        const w = window.open(dataUrl, '_blank');
        if (w) {
          showExportMsg('✅ Fichier ouvert — Appuyez longuement pour enregistrer !');
          return;
        }
      };
      reader.readAsDataURL(blob);
    } catch (err) {
      console.warn('Open in new window failed:', err);
    }

    // Method 3: Anchor download (fallback)
    try {
      const url = URL.createObjectURL(blob);
      const a = document.createElement('a');
      a.href = url;
      a.download = filename;
      a.style.display = 'none';
      document.body.appendChild(a);
      a.click();
      setTimeout(() => {
        document.body.removeChild(a);
        URL.revokeObjectURL(url);
      }, 5000);
    } catch (err) {
      console.warn('Anchor download failed:', err);
      // Method 4: Copy to clipboard as last resort
      try {
        await navigator.clipboard.writeText(content);
        showExportMsg('📋 Contenu copié dans le presse-papiers ! Collez-le dans un fichier.');
      } catch {
        showExportMsg('❌ Téléchargement impossible. Essayez depuis le navigateur Chrome.');
      }
    }
  };

  // --- Excel Export Functions (XLSX) ---
  const exportSalesExcel = async () => {
    const data = sales.map(s => ({
      'Date': s.date,
      'Vendeur': getSalesmanName(s.salesmanId),
      'Client': s.customerName,
      'Produits': s.products,
      'Mode de paiement': s.paymentMethod === 'cash' ? 'Espèces' : s.paymentMethod === 'credit' ? 'Crédit' : 'Chèque',
      'Montant (DA)': s.amount,
      'Notes': s.notes
    }));
    data.push({ 'Date': '', 'Vendeur': '', 'Client': '', 'Produits': 'TOTAL', 'Mode de paiement': '', 'Montant (DA)': sales.reduce((a, s) => a + s.amount, 0), 'Notes': '' });
    const ws = XLSX.utils.json_to_sheet(data);
    ws['!cols'] = [{ wch: 12 }, { wch: 20 }, { wch: 25 }, { wch: 30 }, { wch: 15 }, { wch: 15 }, { wch: 25 }];
    const wb = XLSX.utils.book_new();
    XLSX.utils.book_append_sheet(wb, ws, 'Ventes');
    const buf = XLSX.write(wb, { bookType: 'xlsx', type: 'array' });
    const blob = new Blob([buf], { type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet' });
    await shareOrDownloadBlob(blob, `ventes_${new Date().toISOString().split('T')[0]}.xlsx`);
    showExportMsg('✅ Fichier Excel des ventes exporté !');
  };

  const exportDebtsExcel = async () => {
    const data = debts.map(d => ({
      'Date': d.date,
      'Vendeur': getSalesmanName(d.salesmanId),
      'Client': d.customerName,
      'Description': d.description,
      'Montant total (DA)': d.amount,
      'Montant payé (DA)': d.amountPaid,
      'Reste (DA)': d.amount - d.amountPaid,
      'Échéance': d.dueDate,
      'Statut': d.status === 'paid' ? 'Payée' : d.status === 'partial' ? 'Partielle' : 'En attente'
    }));
    const ws = XLSX.utils.json_to_sheet(data);
    ws['!cols'] = [{ wch: 12 }, { wch: 20 }, { wch: 25 }, { wch: 25 }, { wch: 15 }, { wch: 15 }, { wch: 15 }, { wch: 12 }, { wch: 12 }];
    const wb = XLSX.utils.book_new();
    XLSX.utils.book_append_sheet(wb, ws, 'Dettes');
    const buf = XLSX.write(wb, { bookType: 'xlsx', type: 'array' });
    const blob = new Blob([buf], { type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet' });
    await shareOrDownloadBlob(blob, `dettes_${new Date().toISOString().split('T')[0]}.xlsx`);
    showExportMsg('✅ Fichier Excel des dettes exporté !');
  };

  const exportPaymentsExcel = async () => {
    const data = payments.map(p => {
      const debt = debts.find(d => d.id === p.debtId);
      return { 'Date': p.date, 'Client': debt?.customerName || 'N/A', 'Montant versé (DA)': p.amount, 'Note': p.note };
    });
    const ws = XLSX.utils.json_to_sheet(data);
    const wb = XLSX.utils.book_new();
    XLSX.utils.book_append_sheet(wb, ws, 'Paiements');
    const buf = XLSX.write(wb, { bookType: 'xlsx', type: 'array' });
    const blob = new Blob([buf], { type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet' });
    await shareOrDownloadBlob(blob, `paiements_${new Date().toISOString().split('T')[0]}.xlsx`);
    showExportMsg('✅ Fichier Excel des paiements exporté !');
  };

  const exportSalesmenExcel = async () => {
    const data = salesmen.map(s => ({
      'Nom': s.name, 'Téléphone': s.phone, 'Email': s.email, 'Zone': s.zone,
      'Total ventes (DA)': salesPerSalesman[s.id] || 0,
      'Total dettes en cours (DA)': debtsPerSalesman[s.id] || 0
    }));
    const ws = XLSX.utils.json_to_sheet(data);
    const wb = XLSX.utils.book_new();
    XLSX.utils.book_append_sheet(wb, ws, 'Vendeurs');
    const buf = XLSX.write(wb, { bookType: 'xlsx', type: 'array' });
    const blob = new Blob([buf], { type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet' });
    await shareOrDownloadBlob(blob, `vendeurs_${new Date().toISOString().split('T')[0]}.xlsx`);
    showExportMsg('✅ Fichier Excel des vendeurs exporté !');
  };

  // --- Monthly PDF Report (Print-based) ---
  const exportMonthlyPDF = (month?: number, year?: number) => {
    const m = month ?? new Date().getMonth();
    const y = year ?? new Date().getFullYear();
    const monthName = MONTHS[m];
    const monthSales = sales.filter(s => { const d = new Date(s.date); return d.getMonth() === m && d.getFullYear() === y; });
    const monthDebts = debts.filter(d => { const dt = new Date(d.date); return dt.getMonth() === m && dt.getFullYear() === y; });
    const totalSales = monthSales.reduce((a, s) => a + s.amount, 0);
    const cashSales = monthSales.filter(s => s.paymentMethod === 'cash').reduce((a, s) => a + s.amount, 0);
    const creditSales = monthSales.filter(s => s.paymentMethod === 'credit').reduce((a, s) => a + s.amount, 0);
    const checkSales = monthSales.filter(s => s.paymentMethod === 'check').reduce((a, s) => a + s.amount, 0);
    const totalDebtAmount = monthDebts.reduce((a, d) => a + d.amount, 0);
    const totalPaidAmount = monthDebts.reduce((a, d) => a + d.amountPaid, 0);

    const html = `<!DOCTYPE html><html lang="fr"><head><meta charset="UTF-8"><title>Rapport ${monthName} ${y}</title>
<style>*{margin:0;padding:0;box-sizing:border-box}body{font-family:Arial,sans-serif;padding:20px;color:#333;font-size:12px}
h1{text-align:center;color:#1e40af;font-size:22px;margin-bottom:5px}
.sub{text-align:center;color:#666;margin-bottom:20px;font-size:14px}
.section{margin:15px 0;border:1px solid #ddd;border-radius:8px;overflow:hidden}
.section-title{background:#1e40af;color:white;padding:8px 12px;font-weight:bold;font-size:14px}
.stats{display:grid;grid-template-columns:repeat(4,1fr);gap:10px;padding:15px}
.stat{text-align:center;padding:10px;border-radius:8px;background:#f8f9fa}
.stat-value{font-size:18px;font-weight:bold;color:#1e40af}
.stat-label{font-size:10px;color:#666;margin-top:3px}
table{width:100%;border-collapse:collapse;font-size:11px}
th{background:#f1f5f9;padding:6px 8px;text-align:left;border-bottom:2px solid #ddd;font-weight:bold}
td{padding:5px 8px;border-bottom:1px solid #eee}
tr:nth-child(even){background:#f8f9fa}
.total-row{background:#e8f5e9 !important;font-weight:bold}
.footer{text-align:center;margin-top:20px;color:#999;font-size:10px;border-top:1px solid #eee;padding-top:10px}
@media print{body{padding:10px}button{display:none!important}}
</style></head><body>
<h1>📊 Rapport Mensuel — ${monthName} ${y}</h1>
<p class="sub">Gestion des Vendeurs Mobiles</p>
<button onclick="window.print()" style="display:block;margin:10px auto;padding:12px 30px;background:#1e40af;color:white;border:none;border-radius:8px;font-size:16px;font-weight:bold;cursor:pointer">📄 Enregistrer en PDF</button>
<div class="section"><div class="section-title">📊 Résumé Financier</div>
<div class="stats">
<div class="stat"><div class="stat-value">${fmt(totalSales)}</div><div class="stat-label">Total ventes</div></div>
<div class="stat"><div class="stat-value">${fmt(cashSales)}</div><div class="stat-label">Espèces</div></div>
<div class="stat"><div class="stat-value">${fmt(creditSales)}</div><div class="stat-label">Crédit</div></div>
<div class="stat"><div class="stat-value">${fmt(checkSales)}</div><div class="stat-label">Chèque</div></div>
</div></div>
<div class="section"><div class="section-title">🛒 Ventes du mois (${monthSales.length})</div>
<table><thead><tr><th>Date</th><th>Vendeur</th><th>Client</th><th>Produits</th><th>Paiement</th><th style="text-align:right">Montant</th></tr></thead><tbody>
${monthSales.map(s => `<tr><td>${new Date(s.date).toLocaleDateString('fr-FR')}</td><td>${getSalesmanName(s.salesmanId)}</td><td>${s.customerName}</td><td>${s.products}</td><td>${s.paymentMethod === 'cash' ? 'Espèces' : s.paymentMethod === 'credit' ? 'Crédit' : 'Chèque'}</td><td style="text-align:right;font-weight:bold">${fmt(s.amount)}</td></tr>`).join('')}
<tr class="total-row"><td colspan="5">TOTAL</td><td style="text-align:right">${fmt(totalSales)}</td></tr>
</tbody></table></div>
<div class="section"><div class="section-title">👥 Performance par Vendeur</div>
<table><thead><tr><th>Vendeur</th><th>Zone</th><th style="text-align:right">Nb Ventes</th><th style="text-align:right">Total Ventes</th><th style="text-align:right">Dettes en cours</th></tr></thead><tbody>
${salesmen.map(s => { const sv = monthSales.filter(sl => sl.salesmanId === s.id); const sd = monthDebts.filter(d => d.salesmanId === s.id && d.status !== 'paid'); return `<tr><td><strong>${s.name}</strong></td><td>${s.zone}</td><td style="text-align:right">${sv.length}</td><td style="text-align:right;color:#059669;font-weight:bold">${fmt(sv.reduce((a,x)=>a+x.amount,0))}</td><td style="text-align:right;color:#d97706">${fmt(sd.reduce((a,x)=>a+(x.amount-x.amountPaid),0))}</td></tr>`; }).join('')}
</tbody></table></div>
<div class="section"><div class="section-title">💰 Dettes du mois (${monthDebts.length})</div>
<table><thead><tr><th>Client</th><th>Vendeur</th><th style="text-align:right">Total</th><th style="text-align:right">Payé</th><th style="text-align:right">Reste</th><th>Statut</th></tr></thead><tbody>
${monthDebts.map(d => `<tr><td>${d.customerName}</td><td>${getSalesmanName(d.salesmanId)}</td><td style="text-align:right">${fmt(d.amount)}</td><td style="text-align:right;color:#059669">${fmt(d.amountPaid)}</td><td style="text-align:right;color:#dc2626;font-weight:bold">${fmt(d.amount-d.amountPaid)}</td><td>${d.status==='paid'?'✅ Payée':d.status==='partial'?'🔄 Partielle':'⏳ En attente'}</td></tr>`).join('')}
<tr class="total-row"><td colspan="2">TOTAL</td><td style="text-align:right">${fmt(totalDebtAmount)}</td><td style="text-align:right">${fmt(totalPaidAmount)}</td><td style="text-align:right">${fmt(totalDebtAmount-totalPaidAmount)}</td><td></td></tr>
</tbody></table></div>
${overdueDebts.length > 0 ? `<div class="section"><div class="section-title" style="background:#dc2626">🔔 Dettes en Retard (${overdueDebts.length})</div>
<table><thead><tr><th>Client</th><th>Vendeur</th><th>Échéance</th><th style="text-align:right">Reste à payer</th><th>Jours de retard</th></tr></thead><tbody>
${overdueDebts.map(d => { const days = Math.floor((Date.now() - new Date(d.dueDate).getTime()) / 86400000); return `<tr style="background:#fef2f2"><td><strong>${d.customerName}</strong></td><td>${getSalesmanName(d.salesmanId)}</td><td>${new Date(d.dueDate).toLocaleDateString('fr-FR')}</td><td style="text-align:right;color:#dc2626;font-weight:bold">${fmt(d.amount-d.amountPaid)}</td><td style="color:#dc2626;font-weight:bold">${days} jours</td></tr>`; }).join('')}
</tbody></table></div>` : ''}
<div class="footer">Rapport généré le ${new Date().toLocaleDateString('fr-FR', { weekday:'long', year:'numeric', month:'long', day:'numeric' })} — GVM</div>
</body></html>`;
    const w = window.open('', '_blank');
    if (w) { w.document.write(html); w.document.close(); }
    showExportMsg('✅ Rapport PDF ouvert — Appuyez sur "Enregistrer en PDF" !');
  };

  const shareOrDownloadBlob = async (blob: Blob, filename: string) => {
    // Method 1: Web Share API (best for mobile / PWA / TWA)
    if (navigator.share && navigator.canShare) {
      try {
        const file = new File([blob], filename, { type: blob.type });
        if (navigator.canShare({ files: [file] })) {
          await navigator.share({ files: [file], title: filename });
          return;
        }
      } catch (err) {
        if ((err as Error).name === 'AbortError') return;
        console.warn('Share failed:', err);
      }
    }

    // Method 2: Open data URL in new window (works in TWA/APK)
    try {
      const reader = new FileReader();
      reader.onload = () => {
        const dataUrl = reader.result as string;
        const w = window.open(dataUrl, '_blank');
        if (w) {
          showExportMsg('✅ Fichier ouvert — Appuyez longuement pour enregistrer !');
          return;
        }
      };
      reader.readAsDataURL(blob);
    } catch (err) {
      console.warn('Open in new window failed:', err);
    }

    // Method 3: Anchor download (fallback)
    try {
      const url = URL.createObjectURL(blob);
      const a = document.createElement('a');
      a.href = url; a.download = filename; a.style.display = 'none';
      document.body.appendChild(a);
      a.click();
      setTimeout(() => { document.body.removeChild(a); URL.revokeObjectURL(url); }, 5000);
    } catch (err) {
      console.warn('Anchor download failed:', err);
      showExportMsg('❌ Téléchargement impossible. Essayez depuis le navigateur Chrome.');
    }
  };

  // --- Legacy CSV Exports (kept for compatibility) ---
  const exportSalesCSV = async () => {
    const header = 'Date;Vendeur;Client;Produits;Mode de paiement;Montant (DA);Notes\n';
    const rows = sales.map(s => {
      const pm = s.paymentMethod === 'cash' ? 'Espèces' : s.paymentMethod === 'credit' ? 'Crédit' : 'Chèque';
      return `${s.date};${getSalesmanName(s.salesmanId)};${s.customerName};${s.products};${pm};${s.amount};${s.notes}`;
    }).join('\n');
    const total = `\n\nTOTAL;;;; ;${sales.reduce((a, s) => a + s.amount, 0)};\n`;
    await downloadFile(header + rows + total, `ventes_${new Date().toISOString().split('T')[0]}.csv`, 'text/csv');
    showExportMsg('✅ Fichier des ventes exporté avec succès !');
  };

  const exportDebtsCSV = async () => {
    const header = 'Date;Vendeur;Client;Description;Montant total (DA);Montant payé (DA);Reste (DA);Échéance;Statut\n';
    const rows = debts.map(d => {
      const st = d.status === 'paid' ? 'Payée' : d.status === 'partial' ? 'Partielle' : 'En attente';
      return `${d.date};${getSalesmanName(d.salesmanId)};${d.customerName};${d.description};${d.amount};${d.amountPaid};${d.amount - d.amountPaid};${d.dueDate};${st}`;
    }).join('\n');
    const totalDebt = debts.reduce((a, d) => a + d.amount, 0);
    const totalPaid = debts.reduce((a, d) => a + d.amountPaid, 0);
    const total = `\n\nTOTAL;;;;${totalDebt};${totalPaid};${totalDebt - totalPaid};;\n`;
    await downloadFile(header + rows + total, `dettes_${new Date().toISOString().split('T')[0]}.csv`, 'text/csv');
    showExportMsg('✅ Fichier des dettes exporté avec succès !');
  };

  const exportPaymentsCSV = async () => {
    const header = 'Date;Client;Montant versé (DA);Note;Debt ID\n';
    const rows = payments.map(p => {
      const debt = debts.find(d => d.id === p.debtId);
      return `${p.date};${debt?.customerName || 'N/A'};${p.amount};${p.note};${p.debtId}`;
    }).join('\n');
    const total = `\n\nTOTAL;;${payments.reduce((a, p) => a + p.amount, 0)};;\n`;
    await downloadFile(header + rows + total, `paiements_${new Date().toISOString().split('T')[0]}.csv`, 'text/csv');
    showExportMsg('✅ Fichier des paiements exporté avec succès !');
  };

  const exportSalesmenCSV = async () => {
    const header = 'Nom;Téléphone;Email;Zone;Total ventes (DA);Total dettes en cours (DA)\n';
    const rows = salesmen.map(s => {
      const sTotal = salesPerSalesman[s.id] || 0;
      const dTotal = debtsPerSalesman[s.id] || 0;
      return `${s.name};${s.phone};${s.email};${s.zone};${sTotal};${dTotal}`;
    }).join('\n');
    await downloadFile(header + rows, `vendeurs_${new Date().toISOString().split('T')[0]}.csv`, 'text/csv');
    showExportMsg('✅ Fichier des vendeurs exporté avec succès !');
  };

  const exportFullBackup = async () => {
    const backup = {
      version: '1.0',
      exportDate: new Date().toISOString(),
      data: { salesmen, sales, debts, payments }
    };
    const jsonStr = JSON.stringify(backup, null, 2);
    const blob = new Blob([jsonStr], { type: 'application/json;charset=utf-8' });

    // Method 1: Web Share API
    if (navigator.share && navigator.canShare) {
      try {
        const file = new File([blob], `sauvegarde_complete_${new Date().toISOString().split('T')[0]}.json`, { type: 'application/json' });
        if (navigator.canShare({ files: [file] })) {
          await navigator.share({ files: [file], title: 'Sauvegarde GVM' });
          showExportMsg('✅ Sauvegarde partagée avec succès !');
          return;
        }
      } catch (err) {
        if ((err as Error).name === 'AbortError') return;
      }
    }

    // Method 2: Copy to clipboard (most reliable in TWA)
    try {
      await navigator.clipboard.writeText(jsonStr);
      showExportMsg('✅ Sauvegarde copiée ! Collez-la dans un message WhatsApp ou Email pour la garder.');
      return;
    } catch {
      // Continue to fallback
    }

    // Method 3: Show in a new window
    try {
      const w = window.open('', '_blank');
      if (w) {
        w.document.write(`<html><head><title>Sauvegarde GVM</title><style>body{font-family:monospace;padding:20px;white-space:pre-wrap;word-wrap:break-word;font-size:12px}button{display:block;margin:0 auto 20px;padding:15px 30px;background:#059669;color:white;border:none;border-radius:12px;font-size:18px;font-weight:bold;cursor:pointer}</style></head><body><button onclick="const t=document.getElementById('d').textContent;navigator.clipboard.writeText(t).then(()=>alert('✅ Copié !'))">📋 COPIER LA SAUVEGARDE</button><pre id="d">${jsonStr.replace(/</g,'&lt;')}</pre></body></html>`);
        w.document.close();
        showExportMsg('✅ Sauvegarde ouverte — Copiez le contenu pour le garder !');
        return;
      }
    } catch {
      // Continue
    }

    // Method 4: Standard download
    await downloadFile(jsonStr, `sauvegarde_complete_${new Date().toISOString().split('T')[0]}.json`, 'application/json');
    showExportMsg('✅ Sauvegarde complète exportée avec succès !');
  };

  const importBackup = (event: React.ChangeEvent<HTMLInputElement>) => {
    const file = event.target.files?.[0];
    if (!file) return;
    const reader = new FileReader();
    reader.onload = (e) => {
      try {
        const backup = JSON.parse(e.target?.result as string);
        if (backup.data && backup.data.salesmen && backup.data.sales && backup.data.debts && backup.data.payments) {
          setSalesmen(backup.data.salesmen);
          setSales(backup.data.sales);
          setDebts(backup.data.debts);
          setPayments(backup.data.payments);
          showImportMsg('✅ Données restaurées avec succès ! (' + backup.data.salesmen.length + ' vendeurs, ' + backup.data.sales.length + ' ventes, ' + backup.data.debts.length + ' dettes)');
        } else {
          showImportMsg('❌ Fichier invalide. Utilisez un fichier de sauvegarde exporté depuis cette application.');
        }
      } catch {
        showImportMsg('❌ Erreur de lecture du fichier. Vérifiez que c\'est un fichier JSON valide.');
      }
    };
    reader.readAsText(file);
    event.target.value = '';
  };

  const exportReport = () => {
    const now = new Date();
    const dateStr = now.toLocaleDateString('fr-FR', { weekday: 'long', year: 'numeric', month: 'long', day: 'numeric' });
    const totalSalesAmount = sales.reduce((a, s) => a + s.amount, 0);
    const totalPaidSales = sales.reduce((a, s) => a + (s.paidAmount || 0), 0);
    const totalUnpaidSales = sales.reduce((a, s) => a + (s.unpaidAmount || 0), 0);
    const cashTotal = sales.filter(s => s.paymentMethod === 'cash').reduce((a, s) => a + s.amount, 0);
    const creditTotal = sales.filter(s => s.paymentMethod === 'credit').reduce((a, s) => a + s.amount, 0);
    const checkTotal = sales.filter(s => s.paymentMethod === 'check').reduce((a, s) => a + s.amount, 0);
    const totalDebt = debts.reduce((a, d) => a + d.amount, 0);
    const totalPaidDebt = debts.reduce((a, d) => a + d.amountPaid, 0);
    const pendingDebt = totalDebt - totalPaidDebt;
    const totalPaymentsAmount = payments.reduce((a, p) => a + p.amount, 0);

    const html = `<!DOCTYPE html><html lang="fr"><head><meta charset="UTF-8"><meta name="viewport" content="width=device-width, initial-scale=1.0"><title>Rapport Général — ${dateStr}</title>
<style>
*{margin:0;padding:0;box-sizing:border-box}
body{font-family:'Segoe UI',Arial,sans-serif;padding:15px;color:#333;font-size:12px;background:#f8fafc}
.page{max-width:800px;margin:0 auto;background:white;padding:30px;border-radius:16px;box-shadow:0 4px 20px rgba(0,0,0,0.1)}
h1{text-align:center;color:#1e40af;font-size:24px;margin-bottom:5px}
.sub{text-align:center;color:#666;margin-bottom:5px;font-size:13px}
.date{text-align:center;color:#999;margin-bottom:20px;font-size:11px}
.print-btn{display:block;margin:0 auto 25px;padding:14px 40px;background:linear-gradient(135deg,#1e40af,#4338ca);color:white;border:none;border-radius:12px;font-size:18px;font-weight:bold;cursor:pointer;box-shadow:0 4px 15px rgba(30,64,175,0.3)}
.print-btn:hover{opacity:0.9}
.section{margin:20px 0;border:1px solid #e2e8f0;border-radius:12px;overflow:hidden}
.section-title{padding:10px 16px;font-weight:bold;font-size:14px;color:white;display:flex;align-items:center;gap:8px}
.bg-blue{background:linear-gradient(135deg,#1e40af,#3b82f6)}
.bg-green{background:linear-gradient(135deg,#059669,#10b981)}
.bg-amber{background:linear-gradient(135deg,#d97706,#f59e0b)}
.bg-red{background:linear-gradient(135deg,#dc2626,#ef4444)}
.bg-purple{background:linear-gradient(135deg,#7c3aed,#8b5cf6)}
.bg-teal{background:linear-gradient(135deg,#0d9488,#14b8a6)}
.stats{display:grid;grid-template-columns:repeat(4,1fr);gap:10px;padding:16px}
.stat{text-align:center;padding:12px 8px;border-radius:10px;background:#f8fafc;border:1px solid #e2e8f0}
.stat-value{font-size:18px;font-weight:800}
.stat-label{font-size:10px;color:#64748b;margin-top:3px}
.green{color:#059669}.red{color:#dc2626}.blue{color:#1e40af}.amber{color:#d97706}.purple{color:#7c3aed}.teal{color:#0d9488}
table{width:100%;border-collapse:collapse;font-size:11px}
th{background:#f1f5f9;padding:8px 10px;text-align:left;border-bottom:2px solid #e2e8f0;font-weight:700;color:#475569}
td{padding:7px 10px;border-bottom:1px solid #f1f5f9}
tr:nth-child(even){background:#f8fafc}
tr:hover{background:#eff6ff}
.total-row{background:#ecfdf5 !important;font-weight:bold}
.total-row td{border-top:2px solid #059669;color:#059669}
.badge{display:inline-block;padding:2px 8px;border-radius:20px;font-size:10px;font-weight:700}
.badge-green{background:#dcfce7;color:#166534}
.badge-amber{background:#fef3c7;color:#92400e}
.badge-blue{background:#dbeafe;color:#1e40af}
.badge-red{background:#fee2e2;color:#991b1b}
.progress-bar{width:100%;height:8px;background:#e2e8f0;border-radius:4px;overflow:hidden}
.progress-fill{height:100%;border-radius:4px;transition:width 0.3s}
.footer{text-align:center;margin-top:25px;color:#94a3b8;font-size:10px;border-top:2px solid #e2e8f0;padding-top:15px}
.summary-grid{display:grid;grid-template-columns:1fr 1fr;gap:15px;padding:16px}
.summary-item{padding:12px;border-radius:10px;border:1px solid #e2e8f0}
.overdue-alert{background:#fef2f2;border:2px solid #fecaca;border-radius:10px;padding:12px;margin:8px 16px 16px}
@media print{body{padding:0;background:white}.page{box-shadow:none;padding:15px}button,.print-btn{display:none!important}.section{break-inside:avoid}}
@media (max-width:600px){.stats{grid-template-columns:repeat(2,1fr)}.summary-grid{grid-template-columns:1fr}}
</style></head><body>
<div class="page">
<h1>📊 Rapport Général</h1>
<p class="sub">Gestion des Vendeurs Mobiles — Distribution Alimentaire</p>
<p class="date">Généré le ${dateStr}</p>
<button class="print-btn" onclick="window.print()">📄 Enregistrer en PDF</button>

<!-- RÉSUMÉ FINANCIER -->
<div class="section">
<div class="section-title bg-blue">📊 Résumé Financier Global</div>
<div class="stats">
<div class="stat"><div class="stat-value blue">${fmt(totalSalesAmount)}</div><div class="stat-label">Total des ventes</div></div>
<div class="stat"><div class="stat-value green">${fmt(totalPaidSales)}</div><div class="stat-label">Montant encaissé</div></div>
<div class="stat"><div class="stat-value red">${fmt(totalUnpaidSales)}</div><div class="stat-label">Montant impayé</div></div>
<div class="stat"><div class="stat-value purple">${sales.length}</div><div class="stat-label">Nombre de ventes</div></div>
</div>
</div>

<!-- RÉPARTITION PAR MODE DE PAIEMENT -->
<div class="section">
<div class="section-title bg-green">💰 Répartition par Mode de Paiement</div>
<div class="stats">
<div class="stat"><div class="stat-value green">${fmt(cashTotal)}</div><div class="stat-label">💵 Espèces</div><div style="margin-top:5px"><div class="progress-bar"><div class="progress-fill" style="width:${totalSalesAmount > 0 ? (cashTotal/totalSalesAmount*100) : 0}%;background:#059669"></div></div><div style="text-align:right;font-size:9px;color:#059669;margin-top:2px">${totalSalesAmount > 0 ? (cashTotal/totalSalesAmount*100).toFixed(1) : 0}%</div></div></div>
<div class="stat"><div class="stat-value amber">${fmt(creditTotal)}</div><div class="stat-label">📝 Crédit</div><div style="margin-top:5px"><div class="progress-bar"><div class="progress-fill" style="width:${totalSalesAmount > 0 ? (creditTotal/totalSalesAmount*100) : 0}%;background:#d97706"></div></div><div style="text-align:right;font-size:9px;color:#d97706;margin-top:2px">${totalSalesAmount > 0 ? (creditTotal/totalSalesAmount*100).toFixed(1) : 0}%</div></div></div>
<div class="stat"><div class="stat-value blue">${fmt(checkTotal)}</div><div class="stat-label">🏦 Chèque</div><div style="margin-top:5px"><div class="progress-bar"><div class="progress-fill" style="width:${totalSalesAmount > 0 ? (checkTotal/totalSalesAmount*100) : 0}%;background:#1e40af"></div></div><div style="text-align:right;font-size:9px;color:#1e40af;margin-top:2px">${totalSalesAmount > 0 ? (checkTotal/totalSalesAmount*100).toFixed(1) : 0}%</div></div></div>
<div class="stat"><div class="stat-value teal">${fmt(totalPaymentsAmount)}</div><div class="stat-label">💳 Versements reçus</div></div>
</div>
</div>

<!-- BILAN DES DETTES -->
<div class="section">
<div class="section-title bg-amber">💳 Bilan des Dettes Clients</div>
<div class="stats">
<div class="stat"><div class="stat-value amber">${fmt(totalDebt)}</div><div class="stat-label">Total dettes</div></div>
<div class="stat"><div class="stat-value green">${fmt(totalPaidDebt)}</div><div class="stat-label">Montant payé</div></div>
<div class="stat"><div class="stat-value red">${fmt(pendingDebt)}</div><div class="stat-label">Reste à encaisser</div></div>
<div class="stat"><div class="stat-value purple">${debts.length}</div><div class="stat-label">Nombre de dettes</div></div>
</div>
${pendingDebt > 0 ? `<div style="padding:0 16px 16px"><div class="progress-bar" style="height:12px"><div class="progress-fill" style="width:${(totalPaidDebt/totalDebt*100)}%;background:linear-gradient(90deg,#059669,#10b981)"></div></div><div style="display:flex;justify-content:space-between;font-size:10px;color:#64748b;margin-top:4px"><span>Payé: ${(totalPaidDebt/totalDebt*100).toFixed(1)}%</span><span>Reste: ${(pendingDebt/totalDebt*100).toFixed(1)}%</span></div></div>` : ''}
</div>

<!-- PERFORMANCE PAR VENDEUR -->
<div class="section">
<div class="section-title bg-purple">👥 Performance par Vendeur</div>
<table>
<thead><tr><th>Vendeur</th><th>Zone</th><th>Tél.</th><th style="text-align:center">Nb Ventes</th><th style="text-align:right">Total Ventes</th><th style="text-align:right">Encaissé</th><th style="text-align:right">Impayé</th><th style="text-align:right">Dettes en cours</th></tr></thead>
<tbody>
${salesmen.map(s => {
  const sv = sales.filter(sl => sl.salesmanId === s.id);
  const sTotal = sv.reduce((a, x) => a + x.amount, 0);
  const sPaid = sv.reduce((a, x) => a + (x.paidAmount || 0), 0);
  const sUnpaid = sv.reduce((a, x) => a + (x.unpaidAmount || 0), 0);
  const sd = debts.filter(d => d.salesmanId === s.id && d.status !== 'paid');
  const sdTotal = sd.reduce((a, x) => a + (x.amount - x.amountPaid), 0);
  return `<tr>
    <td><strong>${s.name}</strong></td>
    <td>${s.zone}</td>
    <td>${s.phone}</td>
    <td style="text-align:center"><strong>${sv.length}</strong></td>
    <td style="text-align:right"><strong class="blue">${fmt(sTotal)}</strong></td>
    <td style="text-align:right"><strong class="green">${fmt(sPaid)}</strong></td>
    <td style="text-align:right"><strong class="amber">${fmt(sUnpaid)}</strong></td>
    <td style="text-align:right"><strong class="red">${fmt(sdTotal)}</strong></td>
  </tr>`;
}).join('')}
<tr class="total-row">
  <td colspan="3"><strong>TOTAL</strong></td>
  <td style="text-align:center"><strong>${sales.length}</strong></td>
  <td style="text-align:right"><strong>${fmt(totalSalesAmount)}</strong></td>
  <td style="text-align:right"><strong>${fmt(totalPaidSales)}</strong></td>
  <td style="text-align:right"><strong>${fmt(totalUnpaidSales)}</strong></td>
  <td style="text-align:right"><strong>${fmt(pendingDebt)}</strong></td>
</tr>
</tbody></table>
</div>

<!-- LISTE DES VENTES -->
<div class="section">
<div class="section-title bg-green">🛒 Toutes les Ventes (${sales.length})</div>
<table>
<thead><tr><th>Date</th><th>Vendeur</th><th>Client</th><th>Produits</th><th>Paiement</th><th style="text-align:right">Payé</th><th style="text-align:right">Impayé</th><th style="text-align:right">Total</th></tr></thead>
<tbody>
${sales.sort((a,b) => b.date.localeCompare(a.date)).map(s => `<tr>
  <td>${new Date(s.date).toLocaleDateString('fr-FR')}</td>
  <td>${getSalesmanName(s.salesmanId)}</td>
  <td><strong>${s.customerName}</strong></td>
  <td style="font-size:10px">${s.products}</td>
  <td><span class="badge ${s.paymentMethod==='cash'?'badge-green':s.paymentMethod==='credit'?'badge-amber':'badge-blue'}">${s.paymentMethod==='cash'?'Espèces':s.paymentMethod==='credit'?'Crédit':'Chèque'}</span></td>
  <td style="text-align:right" class="green"><strong>${fmt(s.paidAmount||0)}</strong></td>
  <td style="text-align:right" class="${(s.unpaidAmount||0)>0?'red':''}">${(s.unpaidAmount||0)>0?'<strong>'+fmt(s.unpaidAmount||0)+'</strong>':'—'}</td>
  <td style="text-align:right"><strong>${fmt(s.amount)}</strong></td>
</tr>`).join('')}
<tr class="total-row">
  <td colspan="5"><strong>TOTAL</strong></td>
  <td style="text-align:right"><strong>${fmt(totalPaidSales)}</strong></td>
  <td style="text-align:right"><strong>${fmt(totalUnpaidSales)}</strong></td>
  <td style="text-align:right"><strong>${fmt(totalSalesAmount)}</strong></td>
</tr>
</tbody></table>
</div>

<!-- DETTES EN COURS -->
<div class="section">
<div class="section-title bg-amber">💰 Dettes en Cours (${debts.filter(d=>d.status!=='paid').length})</div>
<table>
<thead><tr><th>Client</th><th>Vendeur</th><th>Description</th><th style="text-align:right">Total</th><th style="text-align:right">Payé</th><th style="text-align:right">Reste</th><th>Échéance</th><th>Statut</th><th>Progression</th></tr></thead>
<tbody>
${debts.filter(d=>d.status!=='paid').sort((a,b) => a.dueDate.localeCompare(b.dueDate)).map(d => {
  const remaining = d.amount - d.amountPaid;
  const progress = d.amount > 0 ? (d.amountPaid / d.amount * 100) : 0;
  const isOverdue = new Date(d.dueDate) < new Date();
  const daysInfo = isOverdue ? Math.floor((Date.now() - new Date(d.dueDate).getTime()) / 86400000) + 'j retard' : '';
  return `<tr style="${isOverdue?'background:#fef2f2':''}">
    <td><strong>${d.customerName}</strong>${isOverdue?'<br><span class="badge badge-red">⚠️ '+daysInfo+'</span>':''}</td>
    <td>${getSalesmanName(d.salesmanId)}</td>
    <td style="font-size:10px">${d.description}</td>
    <td style="text-align:right"><strong>${fmt(d.amount)}</strong></td>
    <td style="text-align:right" class="green"><strong>${fmt(d.amountPaid)}</strong></td>
    <td style="text-align:right" class="red"><strong>${fmt(remaining)}</strong></td>
    <td>${new Date(d.dueDate).toLocaleDateString('fr-FR')}</td>
    <td><span class="badge ${d.status==='partial'?'badge-blue':'badge-amber'}">${d.status==='partial'?'🔄 Partielle':'⏳ En attente'}</span></td>
    <td style="min-width:80px"><div class="progress-bar"><div class="progress-fill" style="width:${progress}%;background:${progress>0?'#3b82f6':'#e2e8f0'}"></div></div><div style="font-size:9px;text-align:right;color:#64748b">${progress.toFixed(0)}%</div></td>
  </tr>`;
}).join('')}
${debts.filter(d=>d.status!=='paid').length > 0 ? `<tr class="total-row">
  <td colspan="3"><strong>TOTAL DETTES EN COURS</strong></td>
  <td style="text-align:right"><strong>${fmt(debts.filter(d=>d.status!=='paid').reduce((a,d)=>a+d.amount,0))}</strong></td>
  <td style="text-align:right"><strong>${fmt(debts.filter(d=>d.status!=='paid').reduce((a,d)=>a+d.amountPaid,0))}</strong></td>
  <td style="text-align:right"><strong>${fmt(pendingDebt)}</strong></td>
  <td colspan="3"></td>
</tr>` : '<tr><td colspan="9" style="text-align:center;padding:20px;color:#94a3b8">✅ Aucune dette en cours</td></tr>'}
</tbody></table>
</div>

<!-- DETTES EN RETARD -->
${overdueDebts.length > 0 ? `<div class="section">
<div class="section-title bg-red">🔔 Dettes en Retard (${overdueDebts.length}) — URGENT</div>
<div class="overdue-alert">
<div style="text-align:center;margin-bottom:10px"><strong style="font-size:22px;color:#dc2626">${fmt(totalOverdueAmount)}</strong><br><span style="font-size:11px;color:#991b1b">Montant total en retard</span></div>
</div>
<table>
<thead><tr><th>Client</th><th>Vendeur</th><th>Échéance</th><th>Jours retard</th><th style="text-align:right">Total</th><th style="text-align:right">Payé</th><th style="text-align:right">Reste à payer</th></tr></thead>
<tbody>
${overdueDebts.map(d => {
  const days = Math.floor((Date.now() - new Date(d.dueDate).getTime()) / 86400000);
  return `<tr style="background:#fef2f2">
    <td><strong>${d.customerName}</strong></td>
    <td>${getSalesmanName(d.salesmanId)}</td>
    <td>${new Date(d.dueDate).toLocaleDateString('fr-FR')}</td>
    <td style="color:#dc2626;font-weight:bold">${days} jours</td>
    <td style="text-align:right">${fmt(d.amount)}</td>
    <td style="text-align:right" class="green">${fmt(d.amountPaid)}</td>
    <td style="text-align:right;color:#dc2626;font-weight:bold">${fmt(d.amount-d.amountPaid)}</td>
  </tr>`;
}).join('')}
</tbody></table>
</div>` : ''}

<!-- DETTES SOLDÉES -->
${debts.filter(d=>d.status==='paid').length > 0 ? `<div class="section">
<div class="section-title bg-teal">✅ Dettes Soldées (${debts.filter(d=>d.status==='paid').length})</div>
<table>
<thead><tr><th>Client</th><th>Vendeur</th><th style="text-align:right">Montant</th><th>Date</th></tr></thead>
<tbody>
${debts.filter(d=>d.status==='paid').map(d => `<tr>
  <td><strong>${d.customerName}</strong></td>
  <td>${getSalesmanName(d.salesmanId)}</td>
  <td style="text-align:right" class="green"><strong>${fmt(d.amount)}</strong></td>
  <td>${new Date(d.date).toLocaleDateString('fr-FR')}</td>
</tr>`).join('')}
<tr class="total-row">
  <td colspan="2"><strong>TOTAL SOLDÉ</strong></td>
  <td style="text-align:right"><strong>${fmt(debts.filter(d=>d.status==='paid').reduce((a,d)=>a+d.amount,0))}</strong></td>
  <td></td>
</tr>
</tbody></table>
</div>` : ''}

<!-- HISTORIQUE DES PAIEMENTS -->
${payments.length > 0 ? `<div class="section">
<div class="section-title bg-teal">💳 Historique des Paiements (${payments.length})</div>
<table>
<thead><tr><th>#</th><th>Date</th><th>Client</th><th style="text-align:right">Montant versé</th><th>Note</th></tr></thead>
<tbody>
${payments.sort((a,b) => b.date.localeCompare(a.date)).map((p, i) => {
  const debt = debts.find(d => d.id === p.debtId);
  return `<tr>
    <td>${i+1}</td>
    <td>${new Date(p.date).toLocaleDateString('fr-FR')}</td>
    <td><strong>${debt?.customerName || 'N/A'}</strong></td>
    <td style="text-align:right" class="green"><strong>${fmt(p.amount)}</strong></td>
    <td style="font-size:10px">${p.note}</td>
  </tr>`;
}).join('')}
<tr class="total-row">
  <td colspan="3"><strong>TOTAL VERSEMENTS</strong></td>
  <td style="text-align:right"><strong>${fmt(totalPaymentsAmount)}</strong></td>
  <td></td>
</tr>
</tbody></table>
</div>` : ''}

<div class="footer">
<p>📊 Rapport généré automatiquement le ${dateStr}</p>
<p style="margin-top:5px">Application de Gestion des Vendeurs Mobiles — © ${new Date().getFullYear()}</p>
</div>
</div>
</body></html>`;

    const w = window.open('', '_blank');
    if (w) { w.document.write(html); w.document.close(); }
    showExportMsg('✅ Rapport PDF ouvert — Appuyez sur "Enregistrer en PDF" !');
  };

  const clearAllData = () => {
    if (confirm('⚠️ Êtes-vous sûr de vouloir supprimer TOUTES les données ? Cette action est irréversible !')) {
      if (confirm('🔴 DERNIÈRE CONFIRMATION : Toutes les données seront perdues définitivement. Continuer ?')) {
        setSalesmen([]);
        setSales([]);
        setDebts([]);
        setPayments([]);
        showImportMsg('🗑️ Toutes les données ont été supprimées.');
      }
    }
  };

  // ==================== RENDER ====================
  return (
    <div className={`min-h-screen flex flex-col transition-colors duration-300 ${darkMode ? 'bg-gray-900 text-gray-100' : 'bg-gradient-to-br from-slate-100 to-blue-50'}`}>
      {/* ===== HEADER ===== */}
      <header className={`shadow-xl ${darkMode ? 'bg-gray-800' : 'bg-gradient-to-r from-blue-700 via-blue-800 to-indigo-900'} text-white`}>
        <div className="max-w-7xl mx-auto px-4 py-4 sm:px-6 lg:px-8">
          <div className="flex items-center justify-between">
          <div className="flex items-center gap-3">
            <div className="bg-white/20 rounded-xl p-2.5">
              <svg className="w-7 h-7 text-white" fill="none" stroke="currentColor" viewBox="0 0 24 24"><path strokeLinecap="round" strokeLinejoin="round" strokeWidth={2} d="M13 7h8m0 0v8m0-8l-8 8-4-4-6 6"/></svg>
            </div>
            <div>
              <h1 className="text-xl font-bold tracking-tight">GVM Distribution</h1>
              <p className="text-blue-200 text-xs">Gestion des Vendeurs Mobiles</p>
            </div>
          </div>
          <div className="flex items-center gap-2">
            {/* Search */}
            <button onClick={() => setShowSearch(!showSearch)} className="bg-white/15 hover:bg-white/25 rounded-xl p-2.5 transition">
              <svg className="w-5 h-5" fill="none" stroke="currentColor" viewBox="0 0 24 24"><path strokeLinecap="round" strokeLinejoin="round" strokeWidth={2} d="M21 21l-6-6m2-5a7 7 0 11-14 0 7 7 0 0114 0z"/></svg>
            </button>
            {/* Dark Mode */}
            <button onClick={() => setDarkMode(!darkMode)} className="bg-white/15 hover:bg-white/25 rounded-xl p-2.5 transition">
              {darkMode ? <svg className="w-5 h-5" fill="none" stroke="currentColor" viewBox="0 0 24 24"><path strokeLinecap="round" strokeLinejoin="round" strokeWidth={2} d="M12 3v1m0 16v1m9-9h-1M4 12H3m15.364 6.364l-.707-.707M6.343 6.343l-.707-.707m12.728 0l-.707.707M6.343 17.657l-.707.707M16 12a4 4 0 11-8 0 4 4 0 018 0z"/></svg>
              : <svg className="w-5 h-5" fill="none" stroke="currentColor" viewBox="0 0 24 24"><path strokeLinecap="round" strokeLinejoin="round" strokeWidth={2} d="M20.354 15.354A9 9 0 018.646 3.646 9.003 9.003 0 0012 21a9.003 9.003 0 008.354-5.646z"/></svg>}
            </button>
            {/* Low Stock Alert */}
            {lowStockProducts.length > 0 && (
              <button onClick={() => setActiveTab('products')} className="relative bg-amber-500/30 hover:bg-amber-500/50 rounded-xl p-2.5 transition" title="Produits en stock faible">
                <svg className="w-5 h-5 text-amber-300" fill="none" stroke="currentColor" viewBox="0 0 24 24"><path strokeLinecap="round" strokeLinejoin="round" strokeWidth={2} d="M20 7l-8-4-8 4m16 0l-8 4m8-4v10l-8 4m0-10L4 7m8 4v10M4 7v10l8 4"/></svg>
                <span className="absolute -top-1 -right-1 bg-amber-500 text-white text-xs font-black w-5 h-5 rounded-full flex items-center justify-center">{lowStockProducts.length}</span>
              </button>
            )}
            {/* Alert Bell */}
            {overdueDebts.length > 0 && (
              <button onClick={() => setModal('overdueAlerts')} className="relative bg-white/15 hover:bg-white/25 rounded-xl p-2.5 transition">
                <svg className="w-5 h-5 text-white" fill="none" stroke="currentColor" viewBox="0 0 24 24"><path strokeLinecap="round" strokeLinejoin="round" strokeWidth={2} d="M15 17h5l-1.405-1.405A2.032 2.032 0 0118 14.158V11a6.002 6.002 0 00-4-5.659V5a2 2 0 10-4 0v.341C7.67 6.165 6 8.388 6 11v3.159c0 .538-.214 1.055-.595 1.436L4 17h5m6 0v1a3 3 0 11-6 0v-1m6 0H9"/></svg>
                <span className="absolute -top-1 -right-1 bg-red-500 text-white text-xs font-black w-5 h-5 rounded-full flex items-center justify-center animate-pulse">{overdueDebts.length}</span>
              </button>
            )}
          </div>
          </div>
          {/* Search Bar */}
          {showSearch && (
            <div className="mt-3 relative">
              <input type="text" value={searchQuery} onChange={e => setSearchQuery(e.target.value)} placeholder="🔍 Rechercher un vendeur, client, produit..." className="w-full bg-white/20 backdrop-blur border border-white/30 rounded-xl px-4 py-3 text-white placeholder-white/60 focus:outline-none focus:ring-2 focus:ring-white/50" autoFocus />
              {searchQuery && <button onClick={() => setSearchQuery('')} className="absolute right-3 top-3 text-white/60 hover:text-white"><IconX /></button>}
              {searchQuery && searchResultsCount > 0 && (
                <div className={`absolute top-full left-0 right-0 mt-2 rounded-xl shadow-2xl max-h-80 overflow-y-auto z-50 ${darkMode ? 'bg-gray-800 border-gray-700' : 'bg-white border-gray-200'} border`}>
                  {searchResults.salesmen.length > 0 && (<div><p className={`px-4 py-2 text-xs font-bold ${darkMode ? 'bg-gray-700 text-gray-300' : 'bg-gray-50 text-gray-500'}`}>👥 Vendeurs ({searchResults.salesmen.length})</p>{searchResults.salesmen.map(s => (<button key={s.id} onClick={() => { openSalesmanProfile(s.id); setShowSearch(false); setSearchQuery(''); }} className={`w-full text-left px-4 py-2 text-sm hover:bg-blue-50 ${darkMode ? 'text-gray-200 hover:bg-gray-700' : 'text-gray-700'}`}><span className="font-medium">{s.name}</span> <span className="text-xs text-gray-400">· {s.zone}</span></button>))}</div>)}
                  {searchResults.sales.length > 0 && (<div><p className={`px-4 py-2 text-xs font-bold ${darkMode ? 'bg-gray-700 text-gray-300' : 'bg-gray-50 text-gray-500'}`}>🛒 Ventes ({searchResults.sales.length})</p>{searchResults.sales.slice(0,5).map(s => (<button key={s.id} onClick={() => { setActiveTab('sales'); setShowSearch(false); setSearchQuery(''); }} className={`w-full text-left px-4 py-2 text-sm hover:bg-blue-50 ${darkMode ? 'text-gray-200 hover:bg-gray-700' : 'text-gray-700'}`}><span className="font-medium">{s.customerName}</span> <span className="text-xs text-gray-400">· {fmt(s.amount)}</span></button>))}</div>)}
                  {searchResults.debts.length > 0 && (<div><p className={`px-4 py-2 text-xs font-bold ${darkMode ? 'bg-gray-700 text-gray-300' : 'bg-gray-50 text-gray-500'}`}>💰 Dettes ({searchResults.debts.length})</p>{searchResults.debts.slice(0,5).map(d => (<button key={d.id} onClick={() => { setActiveTab('debts'); setShowSearch(false); setSearchQuery(''); }} className={`w-full text-left px-4 py-2 text-sm hover:bg-blue-50 ${darkMode ? 'text-gray-200 hover:bg-gray-700' : 'text-gray-700'}`}><span className="font-medium">{d.customerName}</span> <span className="text-xs text-gray-400">· {fmt(d.amount - d.amountPaid)}</span></button>))}</div>)}
                  {searchResults.products.length > 0 && (<div><p className={`px-4 py-2 text-xs font-bold ${darkMode ? 'bg-gray-700 text-gray-300' : 'bg-gray-50 text-gray-500'}`}>📦 Produits ({searchResults.products.length})</p>{searchResults.products.slice(0,5).map(p => (<button key={p.id} onClick={() => { setActiveTab('products'); setShowSearch(false); setSearchQuery(''); }} className={`w-full text-left px-4 py-2 text-sm hover:bg-blue-50 ${darkMode ? 'text-gray-200 hover:bg-gray-700' : 'text-gray-700'}`}><span className="font-medium">{p.name}</span> <span className="text-xs text-gray-400">· {fmt(p.price)}/{p.unit}</span></button>))}</div>)}
                </div>
              )}
              {searchQuery && searchResultsCount === 0 && (
                <div className={`absolute top-full left-0 right-0 mt-2 rounded-xl shadow-2xl p-6 text-center z-50 ${darkMode ? 'bg-gray-800' : 'bg-white'}`}>
                  <p className="text-3xl mb-2">🔍</p>
                  <p className={`font-medium ${darkMode ? 'text-gray-300' : 'text-gray-500'}`}>Aucun résultat pour "{searchQuery}"</p>
                </div>
              )}
            </div>
          )}
        </div>
      </header>

      {/* ===== PWA INSTALL BANNER ===== */}
      {canInstall && showInstallBanner && !isInstalled && (
        <div className="bg-gradient-to-r from-emerald-600 to-teal-600 text-white px-4 py-3">
          <div className="max-w-7xl mx-auto flex flex-col sm:flex-row items-center justify-between gap-2">
            <div className="flex items-center gap-2">
              <span className="text-xl">📲</span>
              <p className="text-sm font-medium">Installez l'application sur votre appareil pour un accès rapide !</p>
            </div>
            <div className="flex items-center gap-2">
              <button
                onClick={handleInstallClick}
                className="bg-white text-emerald-700 px-4 py-1.5 rounded-lg text-sm font-bold hover:bg-emerald-50 transition shadow"
              >
                Installer maintenant
              </button>
              <button
                onClick={() => setShowInstallBanner(false)}
                className="text-white/70 hover:text-white p-1"
              >
                <IconX />
              </button>
            </div>
          </div>
        </div>
      )}

      {isInstalled && showInstallBanner && (
        <div className="bg-gradient-to-r from-green-500 to-emerald-600 text-white px-4 py-2">
          <div className="max-w-7xl mx-auto flex items-center justify-between">
            <p className="text-sm font-medium flex items-center gap-2">✅ Application installée avec succès !</p>
            <button onClick={() => setShowInstallBanner(false)} className="text-white/70 hover:text-white p-1"><IconX /></button>
          </div>
        </div>
      )}

      {/* ===== NAVIGATION ===== */}
      <nav className={`shadow-md sticky top-0 z-30 ${darkMode ? 'bg-gray-800' : 'bg-white'}`}>
        <div className="max-w-7xl mx-auto px-4 sm:px-6 lg:px-8">
          <div className="flex gap-1 overflow-x-auto">
            {([
              ['dashboard', 'Tableau de bord', <IconDashboard key="d" />],
              ['salesmen', 'Vendeurs', <IconUsers key="s" />],
              ['sales', 'Ventes', <IconCart key="v" />],
              ['debts', 'Dettes', <IconDebt key="b" />],
              ['products', '📦 Produits', <span key="p">📦</span>],
              ['targets', '🎯 Objectifs', <span key="t">🎯</span>],
              ['export', '💾 Données', <IconExport key="e" />],
              ['install', '📲 Installer', <IconDownload key="i" />],
            ] as [TabType, string, React.ReactNode][]).map(([key, label, icon]) => (
              <button
                key={key}
                onClick={() => setActiveTab(key)}
                className={`flex items-center gap-2 py-3 px-3 border-b-3 font-medium text-xs whitespace-nowrap transition-all ${
                  activeTab === key
                    ? darkMode ? 'border-blue-400 text-blue-400 bg-blue-900/30' : 'border-blue-600 text-blue-700 bg-blue-50/60'
                    : darkMode ? 'border-transparent text-gray-400 hover:text-gray-200' : 'border-transparent text-gray-500 hover:text-gray-700 hover:border-gray-300'
                }`}
              >
                {icon}{label}
              </button>
            ))}
          </div>
        </div>
      </nav>

      {/* ===== MAIN CONTENT ===== */}
      <main className="flex-1 max-w-7xl w-full mx-auto px-4 py-6 sm:px-6 lg:px-8">

        {/* ========== DASHBOARD ========== */}
        {activeTab === 'dashboard' && (
          <div className="space-y-6">
            {/* Dashboard Filters */}
            <div className="bg-white rounded-xl shadow-sm border border-gray-200 p-5">
              <div className="flex items-center justify-between mb-4">
                <div className="flex items-center gap-2">
                  <div className="bg-blue-100 rounded-lg p-2"><IconFilter /></div>
                  <div>
                    <h3 className="font-bold text-gray-800">Filtrer le tableau de bord</h3>
                    <p className="text-xs text-gray-500">Période sélectionnée : <span className="font-semibold text-blue-600">{dashFilterLabel}</span></p>
                  </div>
                </div>
                {(dashFilterSalesmanId || dashFilterDate || dashFilterMonth || dashFilterYear) && (
                  <button onClick={resetDashFilters} className="text-xs text-red-500 hover:text-red-700 font-medium flex items-center gap-1 bg-red-50 hover:bg-red-100 px-3 py-1.5 rounded-lg transition">
                    <IconX /> Réinitialiser tout
                  </button>
                )}
              </div>
              <div className="grid grid-cols-1 sm:grid-cols-2 lg:grid-cols-4 gap-3">
                <div>
                  <label className="block text-xs font-medium text-gray-600 mb-1">👤 Vendeur</label>
                  <select value={dashFilterSalesmanId} onChange={e => setDashFilterSalesmanId(e.target.value)} className="w-full border border-gray-300 rounded-lg px-3 py-2.5 text-sm focus:ring-2 focus:ring-blue-500 focus:border-blue-500 bg-white">
                    <option value="">Tous les vendeurs</option>
                    {salesmen.map(s => <option key={s.id} value={s.id}>{s.name}</option>)}
                  </select>
                </div>
                <div>
                  <label className="block text-xs font-medium text-gray-600 mb-1">📅 Jour exact</label>
                  <input type="date" value={dashFilterDate} onChange={e => { setDashFilterDate(e.target.value); if (e.target.value) { setDashFilterMonth(''); setDashFilterYear(''); } }} className="w-full border border-gray-300 rounded-lg px-3 py-2.5 text-sm focus:ring-2 focus:ring-blue-500 focus:border-blue-500" />
                </div>
                <div>
                  <label className="block text-xs font-medium text-gray-600 mb-1">🗓️ Mois</label>
                  <select value={dashFilterMonth} onChange={e => { setDashFilterMonth(e.target.value); if (e.target.value) setDashFilterDate(''); }} className="w-full border border-gray-300 rounded-lg px-3 py-2.5 text-sm focus:ring-2 focus:ring-blue-500 focus:border-blue-500 bg-white">
                    <option value="">Tous les mois</option>
                    {MONTHS.map((m, i) => <option key={i} value={(i + 1).toString()}>{m}</option>)}
                  </select>
                </div>
                <div>
                  <label className="block text-xs font-medium text-gray-600 mb-1">📆 Année</label>
                  <select value={dashFilterYear} onChange={e => { setDashFilterYear(e.target.value); if (e.target.value) setDashFilterDate(''); }} className="w-full border border-gray-300 rounded-lg px-3 py-2.5 text-sm focus:ring-2 focus:ring-blue-500 focus:border-blue-500 bg-white">
                    <option value="">Toutes les années</option>
                    {availableYears.map(y => <option key={y} value={y}>{y}</option>)}
                  </select>
                </div>
              </div>
              <div className="flex flex-wrap gap-2 mt-3 pt-3 border-t border-gray-100">
                <span className="text-xs text-gray-500 self-center mr-1">Raccourcis :</span>
                <button onClick={() => { setDashFilterDate(today); setDashFilterMonth(''); setDashFilterYear(''); setDashFilterSalesmanId(''); }} className={`text-xs px-3 py-1 rounded-full font-medium transition ${dashFilterDate === today ? 'bg-blue-600 text-white' : 'bg-gray-100 text-gray-600 hover:bg-blue-100 hover:text-blue-700'}`}>Aujourd'hui</button>
                <button onClick={() => { setDashFilterDate(''); setDashFilterMonth((new Date().getMonth() + 1).toString()); setDashFilterYear(new Date().getFullYear().toString()); setDashFilterSalesmanId(''); }} className={`text-xs px-3 py-1 rounded-full font-medium transition ${!dashFilterDate && dashFilterMonth === (new Date().getMonth() + 1).toString() && dashFilterYear === new Date().getFullYear().toString() ? 'bg-blue-600 text-white' : 'bg-gray-100 text-gray-600 hover:bg-blue-100 hover:text-blue-700'}`}>Ce mois</button>
                <button onClick={() => { setDashFilterDate(''); setDashFilterMonth(''); setDashFilterYear(new Date().getFullYear().toString()); setDashFilterSalesmanId(''); }} className={`text-xs px-3 py-1 rounded-full font-medium transition ${!dashFilterDate && !dashFilterMonth && dashFilterYear === new Date().getFullYear().toString() ? 'bg-blue-600 text-white' : 'bg-gray-100 text-gray-600 hover:bg-blue-100 hover:text-blue-700'}`}>Cette année</button>
                <button onClick={resetDashFilters} className={`text-xs px-3 py-1 rounded-full font-medium transition ${!dashFilterDate && !dashFilterMonth && !dashFilterYear && !dashFilterSalesmanId ? 'bg-blue-600 text-white' : 'bg-gray-100 text-gray-600 hover:bg-blue-100 hover:text-blue-700'}`}>Tout afficher</button>
              </div>
            </div>

            {/* 🔔 Overdue Debt Alerts */}
            {overdueDebts.length > 0 && (
              <div className="bg-gradient-to-r from-red-500 to-rose-600 rounded-xl p-5 text-white shadow-lg animate-pulse-slow">
                <div className="flex items-center justify-between mb-3">
                  <div className="flex items-center gap-3">
                    <div className="bg-white/20 rounded-full p-3"><span className="text-3xl">🔔</span></div>
                    <div>
                      <h3 className="text-xl font-black">Alertes — Dettes en retard !</h3>
                      <p className="text-red-100">{overdueDebts.length} dette(s) ont dépassé la date d'échéance</p>
                    </div>
                  </div>
                  <div className="text-right">
                    <p className="text-3xl font-black">{fmt(totalOverdueAmount)}</p>
                    <p className="text-red-200 text-xs">Montant total en retard</p>
                  </div>
                </div>
                <div className="space-y-2 mt-3">
                  {overdueDebts.slice(0, 3).map(d => {
                    const daysLate = Math.floor((Date.now() - new Date(d.dueDate).getTime()) / 86400000);
                    return (
                      <div key={d.id} className="bg-white/15 rounded-lg p-3 flex items-center justify-between">
                        <div>
                          <p className="font-bold">{d.customerName}</p>
                          <p className="text-xs text-red-200">{getSalesmanName(d.salesmanId)} · {daysLate} jours de retard</p>
                        </div>
                        <div className="text-right">
                          <p className="font-bold text-lg">{fmt(d.amount - d.amountPaid)}</p>
                          <button onClick={() => { openPayModal(d); }} className="text-xs bg-white/30 px-3 py-1 rounded-full mt-1 hover:bg-white/40 transition">💰 Payer</button>
                        </div>
                      </div>
                    );
                  })}
                  {overdueDebts.length > 3 && (
                    <button onClick={() => setModal('overdueAlerts')} className="w-full text-center bg-white/10 rounded-lg py-2 text-sm hover:bg-white/20 transition">
                      Voir les {overdueDebts.length - 3} autres →
                    </button>
                  )}
                </div>
              </div>
            )}
            {soonDueDebts.length > 0 && overdueDebts.length === 0 && (
              <div className="bg-gradient-to-r from-amber-400 to-orange-500 rounded-xl p-4 text-white shadow-lg">
                <div className="flex items-center gap-3">
                  <span className="text-2xl">⚠️</span>
                  <div>
                    <p className="font-bold">{soonDueDebts.length} dette(s) arrivent à échéance dans les 7 prochains jours</p>
                    <p className="text-amber-100 text-sm">Montant: {fmt(soonDueDebts.reduce((a,d) => a + (d.amount - d.amountPaid), 0))}</p>
                  </div>
                </div>
              </div>
            )}

            {/* Stats Cards */}
            <div className="grid grid-cols-1 sm:grid-cols-2 lg:grid-cols-4 gap-4">
              <StatCard color="emerald" label="Total des ventes" value={fmt(dashTotalSales)} sub={`${dashFilteredSales.length} opérations`} icon={<svg className="w-7 h-7" fill="none" stroke="currentColor" viewBox="0 0 24 24"><path strokeLinecap="round" strokeLinejoin="round" strokeWidth={2} d="M12 8c-1.657 0-3 .895-3 2s1.343 2 3 2 3 .895 3 2-1.343 2-3 2m0-8c1.11 0 2.08.402 2.599 1M12 8V7m0 1v8m0 0v1m0-1c-1.11 0-2.08-.402-2.599-1M21 12a9 9 0 11-18 0 9 9 0 0118 0z"/></svg>} />
              <StatCard color="blue" label="Espèces" value={fmt(dashCashSales)} sub={`${dashFilteredSales.filter(s=>s.paymentMethod==='cash').length} opérations`} icon={<svg className="w-7 h-7" fill="none" stroke="currentColor" viewBox="0 0 24 24"><path strokeLinecap="round" strokeLinejoin="round" strokeWidth={2} d="M17 9V7a2 2 0 00-2-2H5a2 2 0 00-2 2v6a2 2 0 002 2h2m2 4h10a2 2 0 002-2v-6a2 2 0 00-2-2H9a2 2 0 00-2 2v6a2 2 0 002 2zm7-5a2 2 0 11-4 0 2 2 0 014 0z"/></svg>} />
              <StatCard color="amber" label="Dettes en cours" value={fmt(dashPendingDebts)} sub={`${dashFilteredDebts.filter(d=>d.status!=='paid').length} dettes`} icon={<svg className="w-7 h-7" fill="none" stroke="currentColor" viewBox="0 0 24 24"><path strokeLinecap="round" strokeLinejoin="round" strokeWidth={2} d="M12 8v4l3 3m6-3a9 9 0 11-18 0 9 9 0 0118 0z"/></svg>} />
              <StatCard color="teal" label="Montant encaissé" value={fmt(dashCollected)} sub={`${dashFilteredDebts.filter(d=>d.amountPaid>0).length} paiements`} icon={<svg className="w-7 h-7" fill="none" stroke="currentColor" viewBox="0 0 24 24"><path strokeLinecap="round" strokeLinejoin="round" strokeWidth={2} d="M9 12l2 2 4-4m6 2a9 9 0 11-18 0 9 9 0 0118 0z"/></svg>} />
            </div>

            {/* Payment method breakdown */}
            <div className="bg-white rounded-xl shadow-sm border border-gray-200 overflow-hidden">
              <div className="px-6 py-4 border-b border-gray-100 bg-gray-50/50">
                <h3 className="text-lg font-semibold text-gray-800">Répartition par mode de paiement</h3>
              </div>
              <div className="p-6">
                <div className="grid grid-cols-1 sm:grid-cols-3 gap-4">
                  <div className="bg-green-50 rounded-xl p-4 border border-green-200">
                    <div className="flex items-center gap-3 mb-2">
                      <div className="w-10 h-10 rounded-lg bg-green-500 flex items-center justify-center text-white text-lg">💵</div>
                      <div>
                        <p className="text-sm text-green-700 font-medium">Espèces</p>
                        <p className="text-xl font-bold text-green-800">{fmt(dashCashSales)}</p>
                      </div>
                    </div>
                    {dashTotalSales > 0 && <div className="mt-2">
                      <div className="w-full bg-green-200 rounded-full h-2">
                        <div className="bg-green-600 h-2 rounded-full transition-all" style={{width: `${(dashCashSales / dashTotalSales * 100)}%`}}></div>
                      </div>
                      <p className="text-xs text-green-600 mt-1 text-right">{(dashCashSales / dashTotalSales * 100).toFixed(1)}%</p>
                    </div>}
                  </div>
                  <div className="bg-amber-50 rounded-xl p-4 border border-amber-200">
                    <div className="flex items-center gap-3 mb-2">
                      <div className="w-10 h-10 rounded-lg bg-amber-500 flex items-center justify-center text-white text-lg">📝</div>
                      <div>
                        <p className="text-sm text-amber-700 font-medium">Crédit</p>
                        <p className="text-xl font-bold text-amber-800">{fmt(dashCreditSales)}</p>
                      </div>
                    </div>
                    {dashTotalSales > 0 && <div className="mt-2">
                      <div className="w-full bg-amber-200 rounded-full h-2">
                        <div className="bg-amber-600 h-2 rounded-full transition-all" style={{width: `${(dashCreditSales / dashTotalSales * 100)}%`}}></div>
                      </div>
                      <p className="text-xs text-amber-600 mt-1 text-right">{(dashCreditSales / dashTotalSales * 100).toFixed(1)}%</p>
                    </div>}
                  </div>
                  <div className="bg-blue-50 rounded-xl p-4 border border-blue-200">
                    <div className="flex items-center gap-3 mb-2">
                      <div className="w-10 h-10 rounded-lg bg-blue-500 flex items-center justify-center text-white text-lg">🏦</div>
                      <div>
                        <p className="text-sm text-blue-700 font-medium">Chèque</p>
                        <p className="text-xl font-bold text-blue-800">{fmt(dashCheckSales)}</p>
                      </div>
                    </div>
                    {dashTotalSales > 0 && <div className="mt-2">
                      <div className="w-full bg-blue-200 rounded-full h-2">
                        <div className="bg-blue-600 h-2 rounded-full transition-all" style={{width: `${(dashCheckSales / dashTotalSales * 100)}%`}}></div>
                      </div>
                      <p className="text-xs text-blue-600 mt-1 text-right">{(dashCheckSales / dashTotalSales * 100).toFixed(1)}%</p>
                    </div>}
                  </div>
                </div>
              </div>
            </div>

            {/* Per-salesman stats */}
            <div className="bg-white rounded-xl shadow-sm border border-gray-200 overflow-hidden">
              <div className="px-6 py-4 border-b border-gray-100 bg-gray-50/50">
                <h3 className="text-lg font-semibold text-gray-800">Performance par vendeur</h3>
              </div>
              {(dashFilterSalesmanId ? salesmen.filter(s => s.id === dashFilterSalesmanId) : salesmen).length === 0 ? (
                <div className="px-6 py-12 text-center text-gray-400">Aucun vendeur trouvé</div>
              ) : (
                <div className="divide-y divide-gray-100">
                  {(dashFilterSalesmanId ? salesmen.filter(s => s.id === dashFilterSalesmanId) : salesmen).map(s => {
                    const sTotal = dashSalesPerSalesman[s.id] || 0;
                    const dTotal = dashDebtsPerSalesman[s.id] || 0;
                    const sCount = dashSalesCountPerSalesman[s.id] || 0;
                    const maxSales = Math.max(...Object.values(dashSalesPerSalesman), 1);
                    return (
                      <div key={s.id} className="px-6 py-4 hover:bg-blue-50/30 transition">
                        <div className="flex flex-col sm:flex-row sm:items-center justify-between gap-3 mb-2">
                          <div className="flex items-center gap-3">
                            <div className="w-11 h-11 rounded-full bg-gradient-to-br from-blue-500 to-indigo-600 flex items-center justify-center text-white font-bold text-sm shadow-md">
                              {s.name.split(' ').map(w => w[0]).join('').slice(0, 2)}
                            </div>
                            <div>
                              <p className="font-semibold text-gray-800">{s.name}</p>
                              <p className="text-xs text-gray-500">{s.zone} · {s.phone}</p>
                            </div>
                          </div>
                          <div className="flex gap-4 text-sm">
                            <div className="text-center bg-emerald-50 rounded-lg px-4 py-2">
                              <p className="text-xs text-gray-500">Ventes</p>
                              <p className="font-bold text-emerald-600">{fmt(sTotal)}</p>
                              <p className="text-xs text-gray-400">{sCount} opérations</p>
                            </div>
                            <div className="text-center bg-amber-50 rounded-lg px-4 py-2">
                              <p className="text-xs text-gray-500">Dettes</p>
                              <p className="font-bold text-amber-600">{fmt(dTotal)}</p>
                            </div>
                          </div>
                        </div>
                        <div className="mt-2">
                          <div className="w-full bg-gray-100 rounded-full h-2">
                            <div className="bg-gradient-to-r from-emerald-400 to-emerald-600 h-2 rounded-full transition-all duration-500" style={{width: `${(sTotal / maxSales * 100)}%`}}></div>
                          </div>
                        </div>
                      </div>
                    );
                  })}
                </div>
              )}
            </div>

            {/* Recent sales & debts */}
            <div className="grid grid-cols-1 lg:grid-cols-2 gap-6">
              <div className="bg-white rounded-xl shadow-sm border border-gray-200 overflow-hidden">
                <div className="px-6 py-4 border-b border-gray-100 bg-gray-50/50 flex items-center justify-between">
                  <h3 className="text-lg font-semibold text-gray-800">Ventes ({dashFilteredSales.length})</h3>
                  <button onClick={() => setActiveTab('sales')} className="text-blue-600 hover:text-blue-800 text-sm font-medium">Voir tout →</button>
                </div>
                <div className="divide-y divide-gray-100">
                  {dashFilteredSales.length === 0 ? (
                    <div className="px-6 py-8 text-center text-gray-400 text-sm">Aucune vente pour cette période</div>
                  ) : dashFilteredSales.slice(0, 6).map(s => (
                    <div key={s.id} className="px-6 py-3 flex items-center justify-between hover:bg-gray-50 transition">
                      <div>
                        <p className="text-sm font-medium text-gray-800">{s.customerName}</p>
                        <p className="text-xs text-gray-500">{getSalesmanName(s.salesmanId)} · {new Date(s.date).toLocaleDateString('fr-FR')}</p>
                      </div>
                      <div className="text-right">
                        <span className="text-sm font-bold text-emerald-600">+{fmt(s.amount)}</span>
                        <p className="text-xs mt-0.5">
                          <span className={`px-1.5 py-0.5 rounded text-xs ${s.paymentMethod === 'cash' ? 'bg-green-100 text-green-600' : s.paymentMethod === 'credit' ? 'bg-amber-100 text-amber-600' : 'bg-blue-100 text-blue-600'}`}>
                            {s.paymentMethod === 'cash' ? 'Espèces' : s.paymentMethod === 'credit' ? 'Crédit' : 'Chèque'}
                          </span>
                        </p>
                      </div>
                    </div>
                  ))}
                  {dashFilteredSales.length > 6 && (
                    <div className="px-6 py-3 text-center">
                      <button onClick={() => setActiveTab('sales')} className="text-sm text-blue-600 hover:text-blue-800 font-medium">
                        + {dashFilteredSales.length - 6} autres ventes →
                      </button>
                    </div>
                  )}
                </div>
              </div>
              <div className="bg-white rounded-xl shadow-sm border border-gray-200 overflow-hidden">
                <div className="px-6 py-4 border-b border-gray-100 bg-gray-50/50 flex items-center justify-between">
                  <h3 className="text-lg font-semibold text-gray-800">Dettes ({dashFilteredDebts.filter(d => d.status !== 'paid').length} en cours)</h3>
                  <button onClick={() => setActiveTab('debts')} className="text-blue-600 hover:text-blue-800 text-sm font-medium">Voir tout →</button>
                </div>
                <div className="divide-y divide-gray-100">
                  {dashFilteredDebts.filter(d => d.status !== 'paid').length === 0 ? (
                    <div className="px-6 py-8 text-center text-gray-400 text-sm">Aucune dette en cours pour cette période</div>
                  ) : dashFilteredDebts.filter(d => d.status !== 'paid').slice(0, 6).map(d => (
                    <div key={d.id} className="px-6 py-3 flex items-center justify-between hover:bg-gray-50 transition">
                      <div>
                        <p className="text-sm font-medium text-gray-800">{d.customerName}</p>
                        <p className="text-xs text-gray-500">{getSalesmanName(d.salesmanId)} · Éch. {new Date(d.dueDate).toLocaleDateString('fr-FR')}</p>
                      </div>
                      <div className="text-right">
                        <span className="text-sm font-bold text-amber-600">{fmt(d.amount - d.amountPaid)}</span>
                        {d.status === 'partial' && <p className="text-xs text-green-600">Payé: {fmt(d.amountPaid)}</p>}
                        <span className={`text-xs px-1.5 py-0.5 rounded ${d.status === 'partial' ? 'bg-blue-100 text-blue-600' : 'bg-amber-100 text-amber-600'}`}>
                          {d.status === 'partial' ? 'Partielle' : 'En attente'}
                        </span>
                      </div>
                    </div>
                  ))}
                </div>
              </div>
            </div>
          </div>
        )}

        {/* ========== SALESMEN TAB ========== */}
        {activeTab === 'salesmen' && (
          <div className="space-y-4">
            <div className="flex flex-col sm:flex-row justify-between items-start sm:items-center gap-3">
              <h2 className="text-xl font-bold text-gray-800">Gestion des Vendeurs ({salesmen.length})</h2>
              <button onClick={() => { setSalesmanForm(emptySalesman); setModal('addSalesman'); }} className="flex items-center gap-2 bg-blue-600 hover:bg-blue-700 text-white px-4 py-2.5 rounded-lg text-sm font-medium shadow transition">
                <IconPlus /> Ajouter un vendeur
              </button>
            </div>

            <div className="grid grid-cols-1 md:grid-cols-2 lg:grid-cols-3 gap-4">
              {salesmen.map(s => {
                const sTotal = salesPerSalesman[s.id] || 0;
                const dTotal = debtsPerSalesman[s.id] || 0;
                const saleCount = sales.filter(sl => sl.salesmanId === s.id).length;
                return (
                  <div key={s.id} className="bg-white rounded-xl shadow-sm border border-gray-200 p-5 hover:shadow-md transition">
                    <div className="flex items-start justify-between mb-3">
                      <div className="flex items-center gap-3">
                        <div className="w-12 h-12 rounded-full bg-gradient-to-br from-blue-500 to-indigo-600 flex items-center justify-center text-white font-bold">
                          {s.name.split(' ').map(w => w[0]).join('').slice(0, 2)}
                        </div>
                        <div>
                          <p className="font-semibold text-gray-800">{s.name}</p>
                          <p className="text-xs text-gray-500">{s.zone}</p>
                        </div>
                      </div>
                      <div className="flex gap-1">
                        <button onClick={() => openSalesmanProfile(s.id)} className="p-1.5 text-gray-400 hover:text-emerald-600 hover:bg-emerald-50 rounded-lg transition" title="Voir profil"><svg className="w-4 h-4" fill="none" stroke="currentColor" viewBox="0 0 24 24"><path strokeLinecap="round" strokeLinejoin="round" strokeWidth={2} d="M15 12a3 3 0 11-6 0 3 3 0 016 0z"/><path strokeLinecap="round" strokeLinejoin="round" strokeWidth={2} d="M2.458 12C3.732 7.943 7.523 5 12 5c4.478 0 8.268 2.943 9.542 7-1.274 4.057-5.064 7-9.542 7-4.477 0-8.268-2.943-9.542-7z"/></svg></button>
                        <button onClick={() => { setSalesmanForm(s); setModal('editSalesman'); }} className="p-1.5 text-gray-400 hover:text-blue-600 hover:bg-blue-50 rounded-lg transition"><IconEdit /></button>
                        <button onClick={() => { setDeleteTargetId(s.id); setModal('deleteSalesman'); }} className="p-1.5 text-gray-400 hover:text-red-600 hover:bg-red-50 rounded-lg transition"><IconTrash /></button>
                      </div>
                    </div>
                    <div className="text-sm text-gray-600 space-y-1 mb-3">
                      <p>📱 {s.phone}</p>
                      <p>📧 {s.email || '—'}</p>
                    </div>
                    <button onClick={() => openSalesmanProfile(s.id)} className="w-full mb-3 text-sm bg-indigo-50 hover:bg-indigo-100 text-indigo-700 py-2 rounded-lg font-medium transition">👤 Voir le profil complet</button>
                    <div className="flex gap-3 pt-3 border-t border-gray-100">
                      <div className="flex-1 text-center bg-emerald-50 rounded-lg py-2">
                        <p className="text-xs text-gray-500">Ventes</p>
                        <p className="text-sm font-bold text-emerald-700">{fmt(sTotal)}</p>
                        <p className="text-xs text-gray-400">{saleCount} opérations</p>
                      </div>
                      <div className="flex-1 text-center bg-amber-50 rounded-lg py-2">
                        <p className="text-xs text-gray-500">Dettes</p>
                        <p className="text-sm font-bold text-amber-700">{fmt(dTotal)}</p>
                      </div>
                    </div>
                  </div>
                );
              })}
            </div>
          </div>
        )}

        {/* ========== SALES TAB ========== */}
        {activeTab === 'sales' && (
          <div className="space-y-4">
            <div className="flex flex-col sm:flex-row justify-between items-start sm:items-center gap-3">
              <h2 className="text-xl font-bold text-gray-800">Ventes Journalières</h2>
              <button onClick={() => { setSaleForm(emptySale); setModal('addSale'); }} className="flex items-center gap-2 bg-emerald-600 hover:bg-emerald-700 text-white px-4 py-2.5 rounded-lg text-sm font-medium shadow transition">
                <IconPlus /> Ajouter une vente
              </button>
            </div>

            {/* Filters */}
            <div className="bg-white rounded-xl shadow-sm border border-gray-200 p-4">
              <div className="flex items-center gap-2 mb-3">
                <IconFilter />
                <h3 className="font-semibold text-gray-700">Filtres</h3>
                {(filterSalesmanId || filterDate || filterMonth || filterYear) && (
                  <button onClick={resetSaleFilters} className="ml-auto text-xs text-red-500 hover:text-red-700 font-medium flex items-center gap-1">
                    <IconX /> Réinitialiser
                  </button>
                )}
              </div>
              <div className="grid grid-cols-1 sm:grid-cols-2 lg:grid-cols-4 gap-3">
                <div>
                  <label className="block text-xs font-medium text-gray-600 mb-1">Vendeur</label>
                  <select value={filterSalesmanId} onChange={e => setFilterSalesmanId(e.target.value)} className="w-full border border-gray-300 rounded-lg px-3 py-2 text-sm focus:ring-2 focus:ring-blue-500 focus:border-blue-500">
                    <option value="">Tous les vendeurs</option>
                    {salesmen.map(s => <option key={s.id} value={s.id}>{s.name}</option>)}
                  </select>
                </div>
                <div>
                  <label className="block text-xs font-medium text-gray-600 mb-1">Date exacte</label>
                  <input type="date" value={filterDate} onChange={e => { setFilterDate(e.target.value); if (e.target.value) { setFilterMonth(''); setFilterYear(''); } }} className="w-full border border-gray-300 rounded-lg px-3 py-2 text-sm focus:ring-2 focus:ring-blue-500 focus:border-blue-500" />
                </div>
                <div>
                  <label className="block text-xs font-medium text-gray-600 mb-1">Mois</label>
                  <select value={filterMonth} onChange={e => { setFilterMonth(e.target.value); if (e.target.value) setFilterDate(''); }} className="w-full border border-gray-300 rounded-lg px-3 py-2 text-sm focus:ring-2 focus:ring-blue-500 focus:border-blue-500">
                    <option value="">Tous les mois</option>
                    {MONTHS.map((m, i) => <option key={i} value={(i + 1).toString()}>{m}</option>)}
                  </select>
                </div>
                <div>
                  <label className="block text-xs font-medium text-gray-600 mb-1">Année</label>
                  <select value={filterYear} onChange={e => { setFilterYear(e.target.value); if (e.target.value) setFilterDate(''); }} className="w-full border border-gray-300 rounded-lg px-3 py-2 text-sm focus:ring-2 focus:ring-blue-500 focus:border-blue-500">
                    <option value="">Toutes les années</option>
                    {availableYears.map(y => <option key={y} value={y}>{y}</option>)}
                  </select>
                </div>
              </div>
            </div>

            {/* Summary bar */}
            <div className="grid grid-cols-2 sm:grid-cols-4 gap-3">
              <div className="bg-white border-2 border-gray-200 rounded-xl p-3 text-center">
                <p className="text-xs text-gray-500">📊 Nombre</p>
                <p className="text-xl font-black text-gray-800">{filteredSales.length}</p>
                <p className="text-xs text-gray-400">ventes</p>
              </div>
              <div className="bg-emerald-50 border-2 border-emerald-200 rounded-xl p-3 text-center">
                <p className="text-xs text-emerald-600">💵 Payé</p>
                <p className="text-xl font-black text-emerald-700">{fmt(filteredSales.reduce((a, s) => a + (s.paidAmount || 0), 0))}</p>
                <p className="text-xs text-emerald-400">encaissé</p>
              </div>
              <div className="bg-red-50 border-2 border-red-200 rounded-xl p-3 text-center">
                <p className="text-xs text-red-600">📝 Impayé</p>
                <p className="text-xl font-black text-red-600">{fmt(filteredSales.reduce((a, s) => a + (s.unpaidAmount || 0), 0))}</p>
                <p className="text-xs text-red-400">dettes</p>
              </div>
              <div className="bg-blue-50 border-2 border-blue-200 rounded-xl p-3 text-center">
                <p className="text-xs text-blue-600">💰 Total</p>
                <p className="text-xl font-black text-blue-700">{fmt(filteredSalesTotal)}</p>
                <p className="text-xs text-blue-400">global</p>
              </div>
            </div>

            {/* Sales Cards (Mobile-Friendly) */}
            <div className="space-y-3">
              {filteredSales.length === 0 ? (
                <div className="bg-white rounded-xl shadow-sm border border-gray-200 px-6 py-12 text-center text-gray-400">Aucune vente trouvée avec ces filtres</div>
              ) : filteredSales.map(s => (
                <div key={s.id} className="bg-white rounded-xl shadow-sm border border-gray-200 overflow-hidden hover:shadow-md transition">
                  {/* Sale Header */}
                  <div className="px-4 py-3 bg-gray-50 flex items-center justify-between border-b border-gray-100">
                    <div className="flex items-center gap-3">
                      <div className="w-10 h-10 rounded-full bg-gradient-to-br from-emerald-500 to-green-600 flex items-center justify-center text-white font-bold text-sm">
                        {s.customerName.split(' ').map(w => w[0]).join('').slice(0, 2).toUpperCase()}
                      </div>
                      <div>
                        <p className="font-bold text-gray-800">{s.customerName}</p>
                        <p className="text-xs text-gray-500">{getSalesmanName(s.salesmanId)} · {new Date(s.date).toLocaleDateString('fr-FR')}</p>
                      </div>
                    </div>
                    <div className="flex gap-1">
                      <button onClick={() => generateInvoice(s)} className="p-1.5 text-gray-400 hover:text-purple-600 hover:bg-purple-50 rounded-lg transition" title="Facture"><svg className="w-4 h-4" fill="none" stroke="currentColor" viewBox="0 0 24 24"><path strokeLinecap="round" strokeLinejoin="round" strokeWidth={2} d="M9 12h6m-6 4h6m2 5H7a2 2 0 01-2-2V5a2 2 0 012-2h5.586a1 1 0 01.707.293l5.414 5.414a1 1 0 01.293.707V19a2 2 0 01-2 2z"/></svg></button>
                      <button onClick={() => { setSaleForm(s); setModal('editSale'); }} className="p-1.5 text-gray-400 hover:text-blue-600 hover:bg-blue-50 rounded-lg transition"><IconEdit /></button>
                      <button onClick={() => { setDeleteTargetId(s.id); setModal('deleteSale'); }} className="p-1.5 text-gray-400 hover:text-red-600 hover:bg-red-50 rounded-lg transition"><IconTrash /></button>
                    </div>
                  </div>

                  {/* Sale Body */}
                  <div className="px-4 py-3">
                    {/* Products */}
                    {s.products && <p className="text-sm text-gray-500 mb-3">📦 {s.products}</p>}

                    {/* Amounts Grid */}
                    <div className="grid grid-cols-3 gap-2 mb-3">
                      <div className="bg-emerald-50 rounded-lg p-2.5 text-center border border-emerald-200">
                        <p className="text-xs text-emerald-600 font-medium">💵 Payé</p>
                        <p className="text-lg font-black text-emerald-700">{fmt(s.paidAmount || 0)}</p>
                      </div>
                      <div className={`rounded-lg p-2.5 text-center border ${(s.unpaidAmount || 0) > 0 ? 'bg-red-50 border-red-200' : 'bg-gray-50 border-gray-200'}`}>
                        <p className={`text-xs font-medium ${(s.unpaidAmount || 0) > 0 ? 'text-red-600' : 'text-gray-400'}`}>📝 Impayé</p>
                        <p className={`text-lg font-black ${(s.unpaidAmount || 0) > 0 ? 'text-red-600' : 'text-gray-300'}`}>{fmt(s.unpaidAmount || 0)}</p>
                      </div>
                      <div className="bg-blue-50 rounded-lg p-2.5 text-center border border-blue-200">
                        <p className="text-xs text-blue-600 font-medium">💰 Total</p>
                        <p className="text-lg font-black text-blue-700">{fmt(s.amount)}</p>
                      </div>
                    </div>

                    {/* Footer */}
                    <div className="flex items-center justify-between">
                      <span className={`px-2.5 py-1 rounded-full text-xs font-bold ${
                        s.paymentMethod === 'cash' ? 'bg-green-100 text-green-700' :
                        s.paymentMethod === 'credit' ? 'bg-amber-100 text-amber-700' :
                        'bg-blue-100 text-blue-700'
                      }`}>
                        {s.paymentMethod === 'cash' ? '💵 Espèces' : s.paymentMethod === 'credit' ? '📝 Crédit' : '🏦 Chèque'}
                      </span>
                      {(s.unpaidAmount || 0) > 0 && (
                        <span className="text-xs text-red-500 font-bold bg-red-50 px-2.5 py-1 rounded-full border border-red-200">
                          ⚠️ Dette créée: {fmt(s.unpaidAmount || 0)}
                        </span>
                      )}
                      {s.notes && <span className="text-xs text-gray-400">📝 {s.notes}</span>}
                    </div>
                  </div>
                </div>
              ))}
            </div>
          </div>
        )}

        {/* ========== DEBTS TAB ========== */}
        {activeTab === 'debts' && (
          <div className="space-y-4">
            <div className="flex flex-col sm:flex-row justify-between items-start sm:items-center gap-3">
              <h2 className="text-xl font-bold text-gray-800">Dettes Clients</h2>
              <button onClick={() => { setDebtForm(emptyDebt); setModal('addDebt'); }} className="flex items-center gap-2 bg-amber-600 hover:bg-amber-700 text-white px-4 py-2.5 rounded-lg text-sm font-medium shadow transition">
                <IconPlus /> Ajouter une dette
              </button>
            </div>

            {/* Filters */}
            <div className="bg-white rounded-xl shadow-sm border border-gray-200 p-4">
              <div className="flex items-center gap-2 mb-3">
                <IconFilter />
                <h3 className="font-semibold text-gray-700">Filtres</h3>
                {(debtFilterSalesmanId || debtFilterStatus) && (
                  <button onClick={resetDebtFilters} className="ml-auto text-xs text-red-500 hover:text-red-700 font-medium flex items-center gap-1">
                    <IconX /> Réinitialiser
                  </button>
                )}
              </div>
              <div className="grid grid-cols-1 sm:grid-cols-2 gap-3">
                <div>
                  <label className="block text-xs font-medium text-gray-600 mb-1">Vendeur</label>
                  <select value={debtFilterSalesmanId} onChange={e => setDebtFilterSalesmanId(e.target.value)} className="w-full border border-gray-300 rounded-lg px-3 py-2 text-sm focus:ring-2 focus:ring-blue-500 focus:border-blue-500">
                    <option value="">Tous les vendeurs</option>
                    {salesmen.map(s => <option key={s.id} value={s.id}>{s.name}</option>)}
                  </select>
                </div>
                <div>
                  <label className="block text-xs font-medium text-gray-600 mb-1">Statut</label>
                  <select value={debtFilterStatus} onChange={e => setDebtFilterStatus(e.target.value)} className="w-full border border-gray-300 rounded-lg px-3 py-2 text-sm focus:ring-2 focus:ring-blue-500 focus:border-blue-500">
                    <option value="">Tous les statuts</option>
                    <option value="pending">En attente</option>
                    <option value="partial">Partiellement payée</option>
                    <option value="paid">Payée</option>
                  </select>
                </div>
              </div>
            </div>

            {/* Summary */}
            <div className="flex flex-wrap gap-4 bg-amber-50 border border-amber-200 rounded-xl p-4">
              <div>
                <span className="text-sm text-amber-700">Total dettes :</span>
                <span className="ml-2 font-bold text-amber-800">{fmt(filteredDebts.reduce((a, d) => a + d.amount, 0))}</span>
              </div>
              <div>
                <span className="text-sm text-amber-700">Reste à payer :</span>
                <span className="ml-2 font-bold text-red-700">{fmt(filteredDebts.reduce((a, d) => a + (d.amount - d.amountPaid), 0))}</span>
              </div>
              <div>
                <span className="text-sm text-amber-700">Déjà payé :</span>
                <span className="ml-2 font-bold text-emerald-700">{fmt(filteredDebts.reduce((a, d) => a + d.amountPaid, 0))}</span>
              </div>
            </div>

            {/* Debts Cards (Mobile Friendly) */}
            <div className="space-y-4">
              {filteredDebts.length === 0 ? (
                <div className="bg-white rounded-xl shadow-sm border border-gray-200 px-6 py-12 text-center text-gray-400">Aucune dette trouvée</div>
              ) : filteredDebts.map(d => {
                const remaining = d.amount - d.amountPaid;
                const progressPercent = d.amount > 0 ? (d.amountPaid / d.amount) * 100 : 0;
                const debtPayments = getDebtPayments(d.id);
                return (
                  <div key={d.id} className={`bg-white rounded-xl shadow-sm border-2 overflow-hidden transition hover:shadow-md ${
                    d.status === 'paid' ? 'border-green-200' : d.status === 'partial' ? 'border-blue-200' : 'border-amber-200'
                  }`}>
                    {/* Header */}
                    <div className={`px-5 py-3 flex items-center justify-between ${
                      d.status === 'paid' ? 'bg-green-50' : d.status === 'partial' ? 'bg-blue-50' : 'bg-amber-50'
                    }`}>
                      <div className="flex items-center gap-3">
                        <div className={`w-10 h-10 rounded-full flex items-center justify-center text-white font-bold text-sm ${
                          d.status === 'paid' ? 'bg-green-500' : d.status === 'partial' ? 'bg-blue-500' : 'bg-amber-500'
                        }`}>
                          {d.customerName.split(' ').map(w => w[0]).join('').slice(0, 2).toUpperCase()}
                        </div>
                        <div>
                          <p className="font-bold text-gray-800">{d.customerName}</p>
                          <p className="text-xs text-gray-500">{getSalesmanName(d.salesmanId)} · {d.description}</p>
                        </div>
                      </div>
                      <span className={`px-3 py-1 rounded-full text-xs font-bold ${
                        d.status === 'paid' ? 'bg-green-100 text-green-700' :
                        d.status === 'partial' ? 'bg-blue-100 text-blue-700' :
                        'bg-amber-100 text-amber-700'
                      }`}>
                        {d.status === 'paid' ? '✅ Payée' : d.status === 'partial' ? '🔄 Partielle' : '⏳ En attente'}
                      </span>
                    </div>

                    {/* Body */}
                    <div className="px-5 py-4">
                      {/* Amounts */}
                      <div className="grid grid-cols-3 gap-3 mb-4">
                        <div className="text-center bg-gray-50 rounded-lg py-2.5 px-2">
                          <p className="text-xs text-gray-500 mb-1">Montant total</p>
                          <p className="text-lg font-bold text-gray-800">{fmt(d.amount)}</p>
                        </div>
                        <div className="text-center bg-emerald-50 rounded-lg py-2.5 px-2">
                          <p className="text-xs text-gray-500 mb-1">Montant payé</p>
                          <p className="text-lg font-bold text-emerald-700">{fmt(d.amountPaid)}</p>
                        </div>
                        <div className="text-center bg-red-50 rounded-lg py-2.5 px-2">
                          <p className="text-xs text-gray-500 mb-1">Reste à payer</p>
                          <p className="text-lg font-bold text-red-600">{fmt(remaining)}</p>
                        </div>
                      </div>

                      {/* Progress Bar */}
                      <div className="mb-4">
                        <div className="flex justify-between text-xs text-gray-500 mb-1">
                          <span>Progression du paiement</span>
                          <span className="font-semibold">{progressPercent.toFixed(1)}%</span>
                        </div>
                        <div className="w-full bg-gray-200 rounded-full h-3">
                          <div
                            className={`h-3 rounded-full transition-all duration-700 ${
                              progressPercent >= 100 ? 'bg-green-500' : progressPercent > 0 ? 'bg-blue-500' : 'bg-gray-300'
                            }`}
                            style={{ width: `${Math.min(progressPercent, 100)}%` }}
                          ></div>
                        </div>
                      </div>

                      {/* Dates */}
                      <div className="flex flex-wrap gap-4 text-xs text-gray-500 mb-4">
                        <span>📅 Date: {new Date(d.date).toLocaleDateString('fr-FR')}</span>
                        <span>⏰ Échéance: {new Date(d.dueDate).toLocaleDateString('fr-FR')}</span>
                        <span>💳 Versements: {debtPayments.length}</span>
                      </div>

                      {/* Action Buttons */}
                      <div className="flex flex-wrap gap-2 pt-3 border-t border-gray-100">
                        {d.status !== 'paid' && (
                          <button
                            onClick={() => openPayModal(d)}
                            className="flex items-center gap-1.5 bg-emerald-600 hover:bg-emerald-700 text-white px-4 py-2 rounded-lg text-sm font-medium shadow-sm transition"
                          >
                            <IconMoney /> Effectuer un paiement
                          </button>
                        )}
                        <button
                          onClick={() => openHistoryModal(d)}
                          className="flex items-center gap-1.5 bg-indigo-100 hover:bg-indigo-200 text-indigo-700 px-4 py-2 rounded-lg text-sm font-medium transition"
                        >
                          <IconHistory /> Historique ({debtPayments.length})
                        </button>
                        <button
                          onClick={() => { setDebtForm(d); setModal('editDebt'); }}
                          className="flex items-center gap-1.5 bg-blue-100 hover:bg-blue-200 text-blue-700 px-3 py-2 rounded-lg text-sm font-medium transition"
                        >
                          <IconEdit /> Modifier
                        </button>
                        <button
                          onClick={() => { setDeleteTargetId(d.id); setModal('deleteDebt'); }}
                          className="flex items-center gap-1.5 bg-red-100 hover:bg-red-200 text-red-700 px-3 py-2 rounded-lg text-sm font-medium transition"
                        >
                          <IconTrash /> Supprimer
                        </button>
                      </div>
                    </div>
                  </div>
                );
              })}
            </div>
          </div>
        )}
        {/* ========== PRODUCTS TAB ========== */}
        {activeTab === 'products' && (
          <div className="space-y-4">
            <div className="flex flex-col sm:flex-row justify-between items-start sm:items-center gap-3">
              <h2 className={`text-xl font-bold ${darkMode ? 'text-white' : 'text-gray-800'}`}>📦 Catalogue des Produits ({products.length})</h2>
              <button onClick={() => { setProductForm(emptyProduct); setModal('addProduct'); }} className="flex items-center gap-2 bg-violet-600 hover:bg-violet-700 text-white px-4 py-2.5 rounded-lg text-sm font-medium shadow transition">
                <IconPlus /> Ajouter un produit
              </button>
            </div>

            {/* Low Stock Alert */}
            {lowStockProducts.length > 0 && (
              <div className="bg-gradient-to-r from-amber-500 to-orange-600 rounded-xl p-4 text-white shadow-lg">
                <div className="flex items-center gap-3 mb-2">
                  <span className="text-2xl">⚠️</span>
                  <div>
                    <p className="font-bold text-lg">Stock faible — {lowStockProducts.length} produit(s) à réapprovisionner</p>
                  </div>
                </div>
                <div className="flex flex-wrap gap-2">
                  {lowStockProducts.map(p => (
                    <span key={p.id} className="bg-white/20 rounded-lg px-3 py-1 text-sm font-medium">{p.name}: <strong>{p.stock}</strong> {p.unit}(s)</span>
                  ))}
                </div>
              </div>
            )}

            {/* Filter */}
            <div className={`rounded-xl shadow-sm border p-4 ${darkMode ? 'bg-gray-800 border-gray-700' : 'bg-white border-gray-200'}`}>
              <div className="flex items-center gap-3">
                <IconFilter />
                <select value={productFilterCategory} onChange={e => setProductFilterCategory(e.target.value)} className={`flex-1 border rounded-lg px-3 py-2 text-sm ${darkMode ? 'bg-gray-700 border-gray-600 text-white' : 'border-gray-300'}`}>
                  <option value="">Toutes les catégories</option>
                  {productCategories.map(c => <option key={c} value={c}>{c}</option>)}
                </select>
              </div>
            </div>

            {/* Stats */}
            <div className="grid grid-cols-2 sm:grid-cols-4 gap-3">
              <div className={`rounded-xl p-3 text-center border-2 ${darkMode ? 'bg-gray-800 border-gray-600' : 'bg-violet-50 border-violet-200'}`}>
                <p className="text-2xl font-black text-violet-600">{products.length}</p>
                <p className="text-xs text-gray-500">Produits</p>
              </div>
              <div className={`rounded-xl p-3 text-center border-2 ${darkMode ? 'bg-gray-800 border-gray-600' : 'bg-blue-50 border-blue-200'}`}>
                <p className="text-2xl font-black text-blue-600">{productCategories.length}</p>
                <p className="text-xs text-gray-500">Catégories</p>
              </div>
              <div className={`rounded-xl p-3 text-center border-2 ${darkMode ? 'bg-gray-800 border-gray-600' : 'bg-emerald-50 border-emerald-200'}`}>
                <p className="text-2xl font-black text-emerald-600">{fmt(products.reduce((a, p) => a + p.price * p.stock, 0))}</p>
                <p className="text-xs text-gray-500">Valeur stock</p>
              </div>
              <div className={`rounded-xl p-3 text-center border-2 ${darkMode ? 'bg-gray-800 border-gray-600' : lowStockProducts.length > 0 ? 'bg-red-50 border-red-200' : 'bg-green-50 border-green-200'}`}>
                <p className={`text-2xl font-black ${lowStockProducts.length > 0 ? 'text-red-600' : 'text-green-600'}`}>{lowStockProducts.length}</p>
                <p className="text-xs text-gray-500">Stock faible</p>
              </div>
            </div>

            {/* Products Grid */}
            <div className="grid grid-cols-1 md:grid-cols-2 lg:grid-cols-3 gap-4">
              {filteredProducts.map(p => (
                <div key={p.id} className={`rounded-xl shadow-sm border overflow-hidden hover:shadow-md transition ${darkMode ? 'bg-gray-800 border-gray-700' : 'bg-white border-gray-200'} ${p.stock <= p.minStock ? 'ring-2 ring-red-400' : ''}`}>
                  <div className={`px-4 py-3 flex items-center justify-between ${darkMode ? 'bg-gray-700' : 'bg-gray-50'} border-b ${darkMode ? 'border-gray-600' : 'border-gray-100'}`}>
                    <div>
                      <p className={`font-bold ${darkMode ? 'text-white' : 'text-gray-800'}`}>{p.name}</p>
                      <span className="text-xs px-2 py-0.5 rounded-full bg-violet-100 text-violet-700 font-medium">{p.category}</span>
                    </div>
                    <div className="flex gap-1">
                      <button onClick={() => { setProductForm(p); setModal('editProduct'); }} className="p-1.5 text-gray-400 hover:text-blue-600 hover:bg-blue-50 rounded-lg transition"><IconEdit /></button>
                      <button onClick={() => { setDeleteTargetId(p.id); setModal('deleteProduct'); }} className="p-1.5 text-gray-400 hover:text-red-600 hover:bg-red-50 rounded-lg transition"><IconTrash /></button>
                    </div>
                  </div>
                  <div className="px-4 py-3">
                    <div className="grid grid-cols-2 gap-3 mb-3">
                      <div className="text-center bg-blue-50 rounded-lg py-2"><p className="text-lg font-black text-blue-700">{fmt(p.price)}</p><p className="text-xs text-gray-500">/{p.unit}</p></div>
                      <div className={`text-center rounded-lg py-2 ${p.stock <= p.minStock ? 'bg-red-50' : 'bg-emerald-50'}`}>
                        <p className={`text-lg font-black ${p.stock <= p.minStock ? 'text-red-600' : 'text-emerald-600'}`}>{p.stock}</p>
                        <p className="text-xs text-gray-500">{p.unit}(s) en stock</p>
                      </div>
                    </div>
                    {p.stock <= p.minStock && <p className="text-xs text-red-500 font-bold bg-red-50 rounded-lg p-2 text-center">⚠️ Stock faible! Min: {p.minStock} {p.unit}(s)</p>}
                    <div className="mt-2"><div className="w-full bg-gray-200 rounded-full h-2"><div className={`h-2 rounded-full transition-all ${p.stock <= p.minStock ? 'bg-red-500' : p.stock <= p.minStock * 2 ? 'bg-amber-500' : 'bg-emerald-500'}`} style={{width: `${Math.min((p.stock / Math.max(p.minStock * 3, 1)) * 100, 100)}%`}}></div></div></div>
                  </div>
                </div>
              ))}
            </div>
          </div>
        )}

        {/* ========== TARGETS TAB ========== */}
        {activeTab === 'targets' && (
          <div className="space-y-4">
            <div className="flex flex-col sm:flex-row justify-between items-start sm:items-center gap-3">
              <h2 className={`text-xl font-bold ${darkMode ? 'text-white' : 'text-gray-800'}`}>🎯 Objectifs & Commissions</h2>
              <button onClick={() => { setTargetForm(emptyTarget); setModal('addTarget'); }} className="flex items-center gap-2 bg-indigo-600 hover:bg-indigo-700 text-white px-4 py-2.5 rounded-lg text-sm font-medium shadow transition">
                <IconPlus /> Définir un objectif
              </button>
            </div>

            {/* Current Month Summary */}
            <div className="bg-gradient-to-r from-indigo-600 to-purple-700 rounded-xl p-6 text-white shadow-lg">
              <h3 className="text-xl font-black mb-1">📊 {MONTHS[new Date().getMonth()]} {new Date().getFullYear()}</h3>
              <p className="text-indigo-200 text-sm">Performance du mois en cours</p>
            </div>

            {/* Targets Cards */}
            <div className="space-y-4">
              {salesmen.map(s => {
                const currentTarget = targets.find(t => t.salesmanId === s.id && t.month === new Date().getMonth() && t.year === new Date().getFullYear());
                const actual = getTargetProgress(currentTarget || { ...emptyTarget, salesmanId: s.id, month: new Date().getMonth(), year: new Date().getFullYear() });
                const targetAmount = currentTarget?.targetAmount || 0;
                const progress = targetAmount > 0 ? (actual / targetAmount) * 100 : 0;
                const commission = getCommission(s.id);
                const achieved = progress >= 100;
                return (
                  <div key={s.id} className={`rounded-xl shadow-sm border-2 overflow-hidden ${darkMode ? 'bg-gray-800 border-gray-700' : 'bg-white'} ${achieved ? 'border-green-400' : 'border-gray-200'}`}>
                    <div className={`px-5 py-4 flex items-center justify-between ${achieved ? 'bg-green-50' : darkMode ? 'bg-gray-700' : 'bg-gray-50'}`}>
                      <div className="flex items-center gap-3">
                        <div className={`w-12 h-12 rounded-full flex items-center justify-center text-white font-bold shadow-md ${achieved ? 'bg-green-500' : 'bg-gradient-to-br from-indigo-500 to-purple-600'}`}>
                          {achieved ? '🏆' : s.name.split(' ').map(w => w[0]).join('').slice(0,2)}
                        </div>
                        <div>
                          <p className={`font-bold text-lg ${darkMode ? 'text-white' : 'text-gray-800'}`}>{s.name}</p>
                          <p className="text-xs text-gray-500">{s.zone} · {s.phone}</p>
                        </div>
                      </div>
                      <div className="flex gap-1">
                        {currentTarget && <button onClick={() => { setTargetForm(currentTarget); setModal('editTarget'); }} className="p-1.5 text-gray-400 hover:text-blue-600 hover:bg-blue-50 rounded-lg transition"><IconEdit /></button>}
                        {currentTarget && <button onClick={() => { setDeleteTargetId(currentTarget.id); setModal('deleteTarget'); }} className="p-1.5 text-gray-400 hover:text-red-600 hover:bg-red-50 rounded-lg transition"><IconTrash /></button>}
                      </div>
                    </div>
                    <div className="px-5 py-4">
                      {/* Progress */}
                      <div className="mb-4">
                        <div className="flex justify-between items-end mb-2">
                          <div>
                            <p className="text-xs text-gray-500">Réalisé</p>
                            <p className={`text-2xl font-black ${achieved ? 'text-green-600' : 'text-indigo-600'}`}>{fmt(actual)}</p>
                          </div>
                          <div className="text-right">
                            <p className="text-xs text-gray-500">Objectif</p>
                            <p className={`text-lg font-bold ${darkMode ? 'text-gray-300' : 'text-gray-600'}`}>{targetAmount > 0 ? fmt(targetAmount) : 'Non défini'}</p>
                          </div>
                        </div>
                        {targetAmount > 0 && (
                          <div>
                            <div className="w-full bg-gray-200 rounded-full h-4 overflow-hidden">
                              <div className={`h-4 rounded-full transition-all duration-1000 ${achieved ? 'bg-gradient-to-r from-green-400 to-emerald-500' : progress > 50 ? 'bg-gradient-to-r from-blue-400 to-indigo-500' : 'bg-gradient-to-r from-amber-400 to-orange-500'}`} style={{width: `${Math.min(progress, 100)}%`}}></div>
                            </div>
                            <div className="flex justify-between mt-1">
                              <span className={`text-sm font-bold ${achieved ? 'text-green-600' : progress > 50 ? 'text-indigo-600' : 'text-amber-600'}`}>{progress.toFixed(1)}%</span>
                              {achieved && <span className="text-sm font-bold text-green-600">🎉 Objectif atteint!</span>}
                              {!achieved && targetAmount > 0 && <span className="text-sm text-gray-400">Reste: {fmt(targetAmount - actual)}</span>}
                            </div>
                          </div>
                        )}
                      </div>
                      {/* Commission */}
                      <div className={`rounded-xl p-3 border ${darkMode ? 'bg-gray-700 border-gray-600' : 'bg-amber-50 border-amber-200'}`}>
                        <div className="flex items-center justify-between">
                          <div className="flex items-center gap-2">
                            <span className="text-xl">💸</span>
                            <div>
                              <p className="text-xs text-gray-500">Commission ({(COMMISSION_RATE*100).toFixed(0)}% sur encaissé)</p>
                              <p className="text-lg font-black text-amber-700">{fmt(commission)}</p>
                            </div>
                          </div>
                          <div className="text-right text-xs text-gray-400">
                            <p>Ventes: {sales.filter(sl => sl.salesmanId === s.id).length}</p>
                            <p>Encaissé: {fmt(sales.filter(sl => sl.salesmanId === s.id).reduce((a, sl) => a + sl.paidAmount, 0))}</p>
                          </div>
                        </div>
                      </div>
                    </div>
                  </div>
                );
              })}
            </div>

            {/* All Targets History */}
            {targets.length > 0 && (
              <div className={`rounded-xl shadow-sm border overflow-hidden ${darkMode ? 'bg-gray-800 border-gray-700' : 'bg-white border-gray-200'}`}>
                <div className={`px-5 py-3 border-b ${darkMode ? 'bg-gray-700 border-gray-600' : 'bg-gray-50 border-gray-100'}`}>
                  <h3 className={`font-bold ${darkMode ? 'text-white' : 'text-gray-800'}`}>📋 Historique des objectifs</h3>
                </div>
                <div className="divide-y divide-gray-100">
                  {targets.map(t => {
                    const actual = getTargetProgress(t);
                    const progress = t.targetAmount > 0 ? (actual / t.targetAmount * 100) : 0;
                    return (
                      <div key={t.id} className="px-5 py-3 flex items-center justify-between">
                        <div>
                          <p className={`font-medium ${darkMode ? 'text-white' : 'text-gray-800'}`}>{getSalesmanName(t.salesmanId)}</p>
                          <p className="text-xs text-gray-500">{MONTHS[t.month]} {t.year}</p>
                        </div>
                        <div className="text-right">
                          <p className="text-sm"><span className={progress >= 100 ? 'text-green-600 font-bold' : 'text-indigo-600 font-bold'}>{fmt(actual)}</span> / {fmt(t.targetAmount)}</p>
                          <p className={`text-xs font-bold ${progress >= 100 ? 'text-green-600' : 'text-gray-400'}`}>{progress.toFixed(0)}% {progress >= 100 ? '✅' : ''}</p>
                        </div>
                      </div>
                    );
                  })}
                </div>
              </div>
            )}
          </div>
        )}

        {/* ========== EXPORT TAB ========== */}
        {activeTab === 'export' && (
          <div className="space-y-6 max-w-3xl mx-auto">
            {/* Success Messages */}
            {exportMsg && (
              <div className="bg-green-100 border-2 border-green-400 rounded-xl p-4 text-green-800 font-bold text-center text-lg animate-pulse shadow-lg">
                {exportMsg}
              </div>
            )}
            {importMsg && (
              <div className={`border-2 rounded-xl p-4 font-bold text-center text-lg shadow-lg ${importMsg.startsWith('✅') ? 'bg-green-100 border-green-400 text-green-800' : importMsg.startsWith('🗑') ? 'bg-amber-100 border-amber-400 text-amber-800' : 'bg-red-100 border-red-400 text-red-800'}`}>
                {importMsg}
              </div>
            )}

            {/* Header */}
            <div className="bg-gradient-to-br from-indigo-600 via-purple-600 to-pink-600 rounded-3xl p-8 text-white text-center shadow-2xl">
              <div className="text-6xl mb-4">💾</div>
              <h2 className="text-3xl font-black mb-2">Exporter & Sauvegarder</h2>
              <p className="text-lg text-purple-200">Téléchargez vos données sur votre téléphone</p>
            </div>

            {/* Quick Stats */}
            <div className="grid grid-cols-2 sm:grid-cols-4 gap-3">
              <div className="bg-white rounded-xl p-4 text-center border border-gray-200 shadow-sm">
                <p className="text-2xl font-black text-blue-600">{salesmen.length}</p>
                <p className="text-xs text-gray-500 mt-1">Vendeurs</p>
              </div>
              <div className="bg-white rounded-xl p-4 text-center border border-gray-200 shadow-sm">
                <p className="text-2xl font-black text-emerald-600">{sales.length}</p>
                <p className="text-xs text-gray-500 mt-1">Ventes</p>
              </div>
              <div className="bg-white rounded-xl p-4 text-center border border-gray-200 shadow-sm">
                <p className="text-2xl font-black text-amber-600">{debts.length}</p>
                <p className="text-xs text-gray-500 mt-1">Dettes</p>
              </div>
              <div className="bg-white rounded-xl p-4 text-center border border-gray-200 shadow-sm">
                <p className="text-2xl font-black text-purple-600">{payments.length}</p>
                <p className="text-xs text-gray-500 mt-1">Paiements</p>
              </div>
            </div>

            {/* === SECTION 0: Monthly PDF Report === */}
            <div className="bg-white rounded-2xl shadow-lg border-2 border-rose-300 overflow-hidden">
              <div className="bg-gradient-to-r from-rose-500 to-red-600 p-5 text-center">
                <div className="text-4xl mb-2">📊</div>
                <h3 className="text-xl font-black text-white">Rapport Mensuel PDF</h3>
                <p className="text-rose-100 text-sm mt-1">Générez un rapport complet pour n'importe quel mois</p>
              </div>
              <div className="p-5 space-y-3">
                <div className="grid grid-cols-2 gap-3">
                  <div>
                    <label className="block text-xs font-medium text-gray-600 mb-1">Mois</label>
                    <select id="pdfMonth" defaultValue={new Date().getMonth()} className="w-full border border-gray-300 rounded-lg px-3 py-2.5 text-sm">
                      {MONTHS.map((m, i) => <option key={i} value={i}>{m}</option>)}
                    </select>
                  </div>
                  <div>
                    <label className="block text-xs font-medium text-gray-600 mb-1">Année</label>
                    <select id="pdfYear" defaultValue={new Date().getFullYear()} className="w-full border border-gray-300 rounded-lg px-3 py-2.5 text-sm">
                      {availableYears.map(y => <option key={y} value={y}>{y}</option>)}
                    </select>
                  </div>
                </div>
                <button onClick={() => {
                  const m = parseInt((document.getElementById('pdfMonth') as HTMLSelectElement).value);
                  const y = parseInt((document.getElementById('pdfYear') as HTMLSelectElement).value);
                  exportMonthlyPDF(m, y);
                }} className="w-full flex items-center gap-4 bg-gradient-to-r from-rose-50 to-red-50 hover:from-rose-100 hover:to-red-100 border-2 border-rose-300 rounded-xl p-5 transition group">
                  <div className="w-16 h-16 bg-gradient-to-br from-rose-500 to-red-600 rounded-xl flex items-center justify-center text-white text-3xl flex-shrink-0 group-hover:scale-110 transition">📄</div>
                  <div className="flex-1 text-left">
                    <p className="font-black text-gray-800 text-xl">Générer le Rapport PDF</p>
                    <p className="text-sm text-gray-500 mt-1">Tableaux des ventes, dettes, performance par vendeur</p>
                    <p className="text-xs text-rose-500 mt-1 font-medium">S'ouvre dans une nouvelle page — Appuyez "Enregistrer en PDF"</p>
                  </div>
                  <span className="text-3xl text-rose-500">📄</span>
                </button>
              </div>
            </div>

            {/* === SECTION 1: Export Excel (XLSX) === */}
            <div className="bg-white rounded-2xl shadow-lg border-2 border-emerald-300 overflow-hidden">
              <div className="bg-emerald-500 p-5 text-center">
                <div className="text-4xl mb-2">📗</div>
                <h3 className="text-xl font-black text-white">Exporter en Excel (.xlsx)</h3>
                <p className="text-emerald-100 text-sm mt-1">Vrai format Excel — S'ouvre directement dans Excel ou Google Sheets</p>
              </div>
              <div className="p-5 space-y-3">
                <button onClick={exportSalesExcel} className="w-full flex items-center gap-4 bg-gradient-to-r from-emerald-50 to-green-50 hover:from-emerald-100 hover:to-green-100 border-2 border-emerald-200 rounded-xl p-4 transition group">
                  <div className="w-14 h-14 bg-emerald-500 rounded-xl flex items-center justify-center text-white text-2xl flex-shrink-0 group-hover:scale-110 transition">🛒</div>
                  <div className="flex-1 text-left">
                    <p className="font-black text-gray-800 text-lg">Ventes en Excel</p>
                    <p className="text-sm text-gray-500">{sales.length} ventes — Total: {fmt(sales.reduce((a, s) => a + s.amount, 0))}</p>
                  </div>
                  <span className="text-2xl text-emerald-500">📗</span>
                </button>
                <button onClick={exportDebtsExcel} className="w-full flex items-center gap-4 bg-gradient-to-r from-amber-50 to-yellow-50 hover:from-amber-100 hover:to-yellow-100 border-2 border-amber-200 rounded-xl p-4 transition group">
                  <div className="w-14 h-14 bg-amber-500 rounded-xl flex items-center justify-center text-white text-2xl flex-shrink-0 group-hover:scale-110 transition">💰</div>
                  <div className="flex-1 text-left">
                    <p className="font-black text-gray-800 text-lg">Dettes en Excel</p>
                    <p className="text-sm text-gray-500">{debts.length} dettes — Reste: {fmt(debts.reduce((a, d) => a + (d.amount - d.amountPaid), 0))}</p>
                  </div>
                  <span className="text-2xl text-amber-500">📗</span>
                </button>
                <button onClick={exportPaymentsExcel} className="w-full flex items-center gap-4 bg-gradient-to-r from-indigo-50 to-purple-50 hover:from-indigo-100 hover:to-purple-100 border-2 border-indigo-200 rounded-xl p-4 transition group">
                  <div className="w-14 h-14 bg-indigo-500 rounded-xl flex items-center justify-center text-white text-2xl flex-shrink-0 group-hover:scale-110 transition">💳</div>
                  <div className="flex-1 text-left">
                    <p className="font-black text-gray-800 text-lg">Paiements en Excel</p>
                    <p className="text-sm text-gray-500">{payments.length} versements</p>
                  </div>
                  <span className="text-2xl text-indigo-500">📗</span>
                </button>
                <button onClick={exportSalesmenExcel} className="w-full flex items-center gap-4 bg-gradient-to-r from-blue-50 to-cyan-50 hover:from-blue-100 hover:to-cyan-100 border-2 border-blue-200 rounded-xl p-4 transition group">
                  <div className="w-14 h-14 bg-blue-500 rounded-xl flex items-center justify-center text-white text-2xl flex-shrink-0 group-hover:scale-110 transition">👥</div>
                  <div className="flex-1 text-left">
                    <p className="font-black text-gray-800 text-lg">Vendeurs en Excel</p>
                    <p className="text-sm text-gray-500">{salesmen.length} vendeurs avec statistiques</p>
                  </div>
                  <span className="text-2xl text-blue-500">📗</span>
                </button>
              </div>
            </div>

            {/* === SECTION 1b: CSV Export (legacy) === */}
            <div className="bg-white rounded-2xl shadow-lg border border-gray-200 overflow-hidden">
              <div className="bg-gray-500 p-4 text-center">
                <h3 className="text-lg font-bold text-white">📊 Export CSV (ancien format)</h3>
              </div>
              <div className="p-4 grid grid-cols-2 gap-2">
                <button onClick={exportSalesCSV} className="text-sm bg-gray-50 hover:bg-gray-100 border border-gray-200 rounded-lg p-3 transition text-gray-700 font-medium">🛒 Ventes CSV</button>
                <button onClick={exportDebtsCSV} className="text-sm bg-gray-50 hover:bg-gray-100 border border-gray-200 rounded-lg p-3 transition text-gray-700 font-medium">💰 Dettes CSV</button>
                <button onClick={exportPaymentsCSV} className="text-sm bg-gray-50 hover:bg-gray-100 border border-gray-200 rounded-lg p-3 transition text-gray-700 font-medium">💳 Paiements CSV</button>
                <button onClick={exportSalesmenCSV} className="text-sm bg-gray-50 hover:bg-gray-100 border border-gray-200 rounded-lg p-3 transition text-gray-700 font-medium">👥 Vendeurs CSV</button>
              </div>
            </div>

            {/* === SECTION 2: Full Report PDF === */}
            <div className="bg-white rounded-2xl shadow-lg border-2 border-purple-300 overflow-hidden">
              <div className="bg-gradient-to-r from-purple-600 to-pink-600 p-5 text-center">
                <div className="text-4xl mb-2">📄</div>
                <h3 className="text-xl font-black text-white">Rapport Général Complet (PDF)</h3>
                <p className="text-purple-200 text-sm mt-1">Rapport professionnel avec toutes les données — Enregistrable en PDF</p>
              </div>
              <div className="p-5">
                <button onClick={exportReport} className="w-full flex items-center gap-4 bg-gradient-to-r from-purple-50 to-pink-50 hover:from-purple-100 hover:to-pink-100 border-2 border-purple-300 rounded-xl p-5 transition group">
                  <div className="w-16 h-16 bg-gradient-to-br from-purple-500 to-pink-500 rounded-xl flex items-center justify-center text-white text-3xl flex-shrink-0 group-hover:scale-110 transition">📊</div>
                  <div className="flex-1 text-left">
                    <p className="font-black text-gray-800 text-xl">Générer le Rapport PDF Complet</p>
                    <p className="text-sm text-gray-500 mt-1">Résumé financier • Répartition paiements • Performance vendeurs • Liste des ventes • Dettes en cours • Dettes en retard • Historique des paiements</p>
                    <p className="text-xs text-purple-500 mt-1 font-medium">📄 S'ouvre dans une nouvelle page — Appuyez "Enregistrer en PDF"</p>
                  </div>
                  <span className="text-3xl text-purple-500">📄</span>
                </button>
                <div className="mt-3 bg-purple-50 rounded-xl p-3 border border-purple-200">
                  <p className="text-sm text-purple-700 text-center"><strong>💡 Comment sauvegarder :</strong> Le rapport s'ouvre dans une nouvelle page → Appuyez sur le bouton bleu <strong>"📄 Enregistrer en PDF"</strong> → Choisissez "Enregistrer en PDF" comme imprimante</p>
                </div>
              </div>
            </div>

            {/* === SECTION: Cloud Sync === */}
            <div className="bg-white rounded-2xl shadow-lg border-2 border-cyan-300 overflow-hidden">
              <div className="bg-gradient-to-r from-cyan-500 to-blue-600 p-5 text-center">
                <div className="text-4xl mb-2">☁️</div>
                <h3 className="text-xl font-black text-white">Synchronisation entre appareils</h3>
                <p className="text-cyan-100 text-sm mt-1">Transférez vos données vers un autre téléphone</p>
              </div>
              <div className="p-5 space-y-4">
                {syncMsg && <div className={`p-3 rounded-xl text-center font-bold ${syncMsg.startsWith('✅') ? 'bg-green-100 text-green-800' : 'bg-red-100 text-red-800'}`}>{syncMsg}</div>}
                
                {/* Generate Code */}
                <div className="bg-cyan-50 rounded-xl p-4 border border-cyan-200">
                  <h4 className="font-bold text-cyan-800 mb-2 flex items-center gap-2">📤 Envoyer les données</h4>
                  <p className="text-sm text-cyan-700 mb-3">Générez un code, puis envoyez-le via WhatsApp ou SMS à l'autre appareil</p>
                  <button onClick={generateSyncCode} className="w-full bg-cyan-600 hover:bg-cyan-700 text-white py-3 rounded-xl font-bold text-lg transition">☁️ Générer le code de synchronisation</button>
                  {syncCode && (
                    <div className="mt-3 space-y-2">
                      <textarea readOnly value={syncCode} className="w-full h-24 border border-cyan-300 rounded-lg p-2 text-xs font-mono bg-white" />
                      <div className="flex gap-2">
                        <button onClick={() => { navigator.clipboard?.writeText(syncCode); setSyncMsg('✅ Code copié !'); setTimeout(() => setSyncMsg(''), 2000); }} className="flex-1 bg-cyan-100 hover:bg-cyan-200 text-cyan-800 py-2 rounded-lg font-bold transition">📋 Copier</button>
                        <button onClick={() => { if (navigator.share) { navigator.share({ text: syncCode, title: 'Code GVM' }); } }} className="flex-1 bg-green-100 hover:bg-green-200 text-green-800 py-2 rounded-lg font-bold transition">📤 Partager</button>
                      </div>
                    </div>
                  )}
                </div>

                {/* Import Code */}
                <div className="bg-indigo-50 rounded-xl p-4 border border-indigo-200">
                  <h4 className="font-bold text-indigo-800 mb-2 flex items-center gap-2">📥 Recevoir les données</h4>
                  <p className="text-sm text-indigo-700 mb-3">Collez le code reçu de l'autre appareil</p>
                  <textarea value={syncImportCode} onChange={e => setSyncImportCode(e.target.value)} placeholder="Collez le code de synchronisation ici..." className="w-full h-24 border border-indigo-300 rounded-lg p-2 text-xs font-mono mb-2" />
                  <button onClick={applySyncCode} disabled={!syncImportCode.trim()} className={`w-full py-3 rounded-xl font-bold text-lg transition ${syncImportCode.trim() ? 'bg-indigo-600 hover:bg-indigo-700 text-white' : 'bg-gray-200 text-gray-400 cursor-not-allowed'}`}>📥 Synchroniser les données</button>
                </div>

                <div className="bg-amber-50 rounded-xl p-3 border border-amber-200 text-center">
                  <p className="text-sm text-amber-700"><strong>💡 Comment ça marche :</strong> Le code contient toutes vos données. Envoyez-le par WhatsApp, SMS ou Email à l'autre appareil, puis collez-le ici.</p>
                </div>
              </div>
            </div>

            {/* === SECTION 3: Full Backup === */}
            <div className="bg-white rounded-2xl shadow-lg border-2 border-blue-300 overflow-hidden">
              <div className="bg-gradient-to-r from-blue-600 to-cyan-600 p-5 text-center">
                <div className="text-4xl mb-2">💾</div>
                <h3 className="text-xl font-black text-white">Sauvegarde Complète</h3>
                <p className="text-blue-200 text-sm mt-1">Exportez toutes vos données pour les restaurer plus tard</p>
              </div>
              <div className="p-5 space-y-4">
                <button onClick={exportFullBackup} className="w-full flex items-center gap-4 bg-gradient-to-r from-blue-50 to-cyan-50 hover:from-blue-100 hover:to-cyan-100 border-2 border-blue-300 rounded-xl p-5 transition group">
                  <div className="w-16 h-16 bg-gradient-to-br from-blue-500 to-cyan-500 rounded-xl flex items-center justify-center text-white text-3xl flex-shrink-0 group-hover:scale-110 transition">⬇️</div>
                  <div className="flex-1 text-left">
                    <p className="font-black text-gray-800 text-xl">Télécharger la Sauvegarde</p>
                    <p className="text-sm text-gray-500 mt-1">Toutes les données : vendeurs, ventes, dettes, paiements</p>
                    <p className="text-xs text-blue-500 mt-1 font-medium">Format .json — Pour restauration</p>
                  </div>
                </button>

                <div className="bg-blue-50 rounded-xl p-4 border border-blue-200">
                  <p className="font-bold text-blue-800 mb-2 text-center">💡 Astuce importante</p>
                  <p className="text-sm text-blue-700 text-center">
                    Faites une sauvegarde régulièrement et envoyez le fichier à vous-même par <strong>WhatsApp</strong> ou <strong>Email</strong> pour ne jamais perdre vos données !
                  </p>
                </div>
              </div>
            </div>

            {/* === SECTION 4: Import/Restore === */}
            <div className="bg-white rounded-2xl shadow-lg border-2 border-teal-300 overflow-hidden">
              <div className="bg-gradient-to-r from-teal-500 to-emerald-600 p-5 text-center">
                <div className="text-4xl mb-2">📥</div>
                <h3 className="text-xl font-black text-white">Restaurer une Sauvegarde</h3>
                <p className="text-teal-100 text-sm mt-1">Importez un fichier de sauvegarde pour récupérer vos données</p>
              </div>
              <div className="p-5 space-y-4">
                <div className="bg-amber-50 border-2 border-amber-300 rounded-xl p-4">
                  <p className="text-amber-800 font-bold flex items-center gap-2 mb-1">⚠️ Attention</p>
                  <p className="text-sm text-amber-700">La restauration remplacera <strong>toutes les données actuelles</strong>. Faites une sauvegarde avant si nécessaire.</p>
                </div>
                <label className="w-full flex items-center gap-4 bg-gradient-to-r from-teal-50 to-emerald-50 hover:from-teal-100 hover:to-emerald-100 border-2 border-teal-300 rounded-xl p-5 transition cursor-pointer group">
                  <div className="w-16 h-16 bg-gradient-to-br from-teal-500 to-emerald-500 rounded-xl flex items-center justify-center text-white text-3xl flex-shrink-0 group-hover:scale-110 transition">📂</div>
                  <div className="flex-1 text-left">
                    <p className="font-black text-gray-800 text-xl">Choisir un fichier</p>
                    <p className="text-sm text-gray-500 mt-1">Sélectionnez le fichier .json de sauvegarde</p>
                  </div>
                  <input type="file" accept=".json" onChange={importBackup} className="hidden" />
                </label>
              </div>
            </div>

            {/* === SECTION 5: Danger Zone === */}
            <div className="bg-white rounded-2xl shadow-lg border-2 border-red-300 overflow-hidden">
              <div className="bg-red-600 p-5 text-center">
                <div className="text-4xl mb-2">🗑️</div>
                <h3 className="text-xl font-black text-white">Zone Danger</h3>
                <p className="text-red-200 text-sm mt-1">Actions irréversibles</p>
              </div>
              <div className="p-5">
                <button onClick={clearAllData} className="w-full flex items-center gap-4 bg-red-50 hover:bg-red-100 border-2 border-red-300 rounded-xl p-4 transition group">
                  <div className="w-14 h-14 bg-red-500 rounded-xl flex items-center justify-center text-white text-2xl flex-shrink-0 group-hover:scale-110 transition">⚠️</div>
                  <div className="flex-1 text-left">
                    <p className="font-black text-red-700 text-lg">Supprimer toutes les données</p>
                    <p className="text-sm text-red-500">Efface tous les vendeurs, ventes, dettes et paiements</p>
                    <p className="text-xs text-red-400 mt-1">⚠️ Cette action est irréversible !</p>
                  </div>
                </button>
              </div>
            </div>

            {/* Help Note */}
            <div className="bg-gray-50 rounded-2xl p-6 border border-gray-200 text-center">
              <p className="text-4xl mb-3">📱</p>
              <h4 className="font-bold text-gray-700 mb-2">Comment ouvrir les fichiers CSV ?</h4>
              <div className="text-sm text-gray-600 space-y-2">
                <p>📊 <strong>Google Sheets</strong> : Ouvrez Google Sheets → Fichier → Importer</p>
                <p>📗 <strong>Microsoft Excel</strong> : Double-cliquez sur le fichier CSV</p>
                <p>📱 <strong>Sur téléphone</strong> : Utilisez l'app "Google Sheets" ou "WPS Office"</p>
              </div>
              <div className="mt-4 bg-blue-50 rounded-xl p-3 border border-blue-200">
                <p className="text-xs text-blue-700"><strong>💡 Note :</strong> Les fichiers CSV utilisent le séparateur <strong>point-virgule (;)</strong> pour la compatibilité avec Excel français.</p>
              </div>
            </div>
          </div>
        )}

        {/* ========== INSTALL TAB ========== */}
        {activeTab === 'install' && (
          <div className="space-y-6 max-w-2xl mx-auto">

            {/* ===== HERO - Big simple message ===== */}
            <div className="bg-gradient-to-br from-blue-600 via-indigo-600 to-purple-700 rounded-3xl p-8 text-white text-center shadow-2xl">
              <div className="text-7xl mb-4">📱</div>
              <h2 className="text-3xl font-black mb-3">Installez l'application</h2>
              <p className="text-xl text-blue-100 mb-2">sur votre téléphone</p>
              <div className="inline-flex items-center gap-2 bg-white/20 rounded-full px-5 py-2 mt-3">
                <span className="text-2xl">✅</span>
                <span className="font-semibold text-lg">Pas besoin d'ordinateur</span>
              </div>
            </div>

            {/* ===== DIRECT INSTALL BUTTON ===== */}
            {canInstall && !isInstalled && (
              <div className="bg-gradient-to-r from-green-500 to-emerald-600 rounded-3xl p-8 text-center shadow-xl">
                <div className="text-6xl mb-4">⚡</div>
                <h3 className="text-2xl font-black text-white mb-3">Cliquez ici pour installer</h3>
                <button
                  onClick={handleInstallClick}
                  className="bg-white text-green-700 px-10 py-5 rounded-2xl text-xl font-black hover:bg-green-50 transition shadow-xl inline-flex items-center gap-3 animate-pulse"
                >
                  📲 INSTALLER MAINTENANT
                </button>
                <p className="text-green-100 text-sm mt-4">C'est gratuit et ça prend 5 secondes !</p>
              </div>
            )}

            {isInstalled && (
              <div className="bg-green-50 border-4 border-green-300 rounded-3xl p-8 text-center">
                <div className="text-6xl mb-3">🎉</div>
                <h3 className="text-2xl font-black text-green-800">Déjà installée !</h3>
                <p className="text-green-600 mt-2 text-lg">Votre application fonctionne parfaitement</p>
              </div>
            )}

            {/* ===== STEP BY STEP : ANDROID ===== */}
            <div className="bg-white rounded-3xl shadow-xl overflow-hidden border-4 border-green-400">
              {/* Header */}
              <div className="bg-green-500 p-6 text-center">
                <div className="text-5xl mb-2">🤖</div>
                <h3 className="text-2xl font-black text-white">Android</h3>
                <p className="text-green-100 mt-1">Avec Google Chrome</p>
                <span className="inline-block mt-2 bg-yellow-400 text-yellow-900 text-sm font-black px-4 py-1.5 rounded-full">⭐ LE PLUS FACILE</span>
              </div>

              {/* Steps */}
              <div className="p-6 space-y-0">
                {/* Step 1 */}
                <div className="flex gap-4 pb-6 border-l-4 border-green-300 ml-6 pl-6 relative">
                  <div className="absolute -left-7 top-0 w-10 h-10 rounded-full bg-green-500 flex items-center justify-center text-white font-black text-lg shadow-lg">1</div>
                  <div className="flex-1 bg-green-50 rounded-2xl p-5 border-2 border-green-200">
                    <p className="text-xl font-black text-gray-800">Ouvrez Chrome</p>
                    <p className="text-gray-500 mt-1">sur votre téléphone Android</p>
                    <div className="mt-3 flex items-center gap-3 bg-white rounded-xl p-3 border border-green-200">
                      <div className="w-10 h-10 rounded-full bg-gradient-to-br from-red-500 via-yellow-400 to-green-500 flex items-center justify-center text-white font-bold text-lg">G</div>
                      <span className="font-semibold text-gray-700">Google Chrome</span>
                    </div>
                  </div>
                </div>

                {/* Step 2 */}
                <div className="flex gap-4 pb-6 border-l-4 border-green-300 ml-6 pl-6 relative">
                  <div className="absolute -left-7 top-0 w-10 h-10 rounded-full bg-green-500 flex items-center justify-center text-white font-black text-lg shadow-lg">2</div>
                  <div className="flex-1 bg-green-50 rounded-2xl p-5 border-2 border-green-200">
                    <p className="text-xl font-black text-gray-800">Appuyez sur les 3 points</p>
                    <p className="text-gray-500 mt-1">en haut à droite ↗️</p>
                    <div className="mt-3 flex justify-center">
                      <div className="bg-gray-800 rounded-xl px-8 py-4 flex flex-col items-center gap-1.5">
                        <div className="w-1.5 h-1.5 rounded-full bg-white"></div>
                        <div className="w-1.5 h-1.5 rounded-full bg-white"></div>
                        <div className="w-1.5 h-1.5 rounded-full bg-white"></div>
                      </div>
                    </div>
                    <p className="text-center text-sm text-green-600 mt-2 font-medium">👆 Ça ressemble à ça</p>
                  </div>
                </div>

                {/* Step 3 */}
                <div className="flex gap-4 pb-6 border-l-4 border-green-300 ml-6 pl-6 relative">
                  <div className="absolute -left-7 top-0 w-10 h-10 rounded-full bg-green-500 flex items-center justify-center text-white font-black text-lg shadow-lg">3</div>
                  <div className="flex-1 bg-green-50 rounded-2xl p-5 border-2 border-green-200">
                    <p className="text-xl font-black text-gray-800">Cherchez dans le menu :</p>
                    <div className="mt-4 space-y-3">
                      <div className="bg-white rounded-xl p-4 border-2 border-green-400 flex items-center gap-3 shadow-sm">
                        <span className="text-3xl">📲</span>
                        <div>
                          <p className="font-black text-green-700 text-lg">"Installer l'application"</p>
                          <p className="text-xs text-gray-400">ou bien</p>
                        </div>
                      </div>
                      <div className="bg-white rounded-xl p-4 border-2 border-green-400 flex items-center gap-3 shadow-sm">
                        <span className="text-3xl">➕</span>
                        <p className="font-black text-green-700 text-lg">"Ajouter à l'écran d'accueil"</p>
                      </div>
                    </div>
                  </div>
                </div>

                {/* Step 4 - DONE */}
                <div className="flex gap-4 ml-6 pl-6 relative">
                  <div className="absolute -left-7 top-0 w-10 h-10 rounded-full bg-green-500 flex items-center justify-center text-white font-black text-lg shadow-lg">4</div>
                  <div className="flex-1 bg-gradient-to-br from-green-100 to-emerald-100 rounded-2xl p-6 border-2 border-green-400">
                    <p className="text-xl font-black text-gray-800">Appuyez sur "Installer"</p>
                    <div className="mt-4 bg-white rounded-2xl p-5 text-center border-2 border-green-300 shadow-inner">
                      <div className="text-5xl mb-2">🎉</div>
                      <p className="text-xl font-black text-green-700">C'est terminé !</p>
                      <p className="text-gray-500 mt-2">L'icône apparaît sur votre écran</p>
                      <div className="mt-3 inline-flex items-center gap-2 bg-green-500 text-white px-5 py-2 rounded-xl font-bold">
                        <span>📱</span> GVM
                      </div>
                    </div>
                  </div>
                </div>
              </div>
            </div>

            {/* ===== STEP BY STEP : iPHONE ===== */}
            <div className="bg-white rounded-3xl shadow-xl overflow-hidden border-4 border-blue-300">
              {/* Header */}
              <div className="bg-blue-500 p-6 text-center">
                <div className="text-5xl mb-2">🍎</div>
                <h3 className="text-2xl font-black text-white">iPhone / iPad</h3>
                <p className="text-blue-100 mt-1">Avec Safari</p>
              </div>

              {/* Steps */}
              <div className="p-6 space-y-0">
                <div className="flex gap-4 pb-6 border-l-4 border-blue-300 ml-6 pl-6 relative">
                  <div className="absolute -left-7 top-0 w-10 h-10 rounded-full bg-blue-500 flex items-center justify-center text-white font-black text-lg shadow-lg">1</div>
                  <div className="flex-1 bg-blue-50 rounded-2xl p-5 border-2 border-blue-200">
                    <p className="text-xl font-black text-gray-800">Ouvrez Safari</p>
                    <p className="text-red-500 font-bold mt-1">⚠️ Pas Chrome ! Seulement Safari</p>
                  </div>
                </div>

                <div className="flex gap-4 pb-6 border-l-4 border-blue-300 ml-6 pl-6 relative">
                  <div className="absolute -left-7 top-0 w-10 h-10 rounded-full bg-blue-500 flex items-center justify-center text-white font-black text-lg shadow-lg">2</div>
                  <div className="flex-1 bg-blue-50 rounded-2xl p-5 border-2 border-blue-200">
                    <p className="text-xl font-black text-gray-800">Appuyez sur ce bouton :</p>
                    <div className="mt-3 flex justify-center">
                      <div className="bg-gray-100 rounded-xl px-8 py-4 flex items-center justify-center">
                        <span className="text-5xl">📤</span>
                      </div>
                    </div>
                    <p className="text-center text-sm text-blue-600 mt-2 font-medium">En bas de l'écran Safari</p>
                  </div>
                </div>

                <div className="flex gap-4 pb-6 border-l-4 border-blue-300 ml-6 pl-6 relative">
                  <div className="absolute -left-7 top-0 w-10 h-10 rounded-full bg-blue-500 flex items-center justify-center text-white font-black text-lg shadow-lg">3</div>
                  <div className="flex-1 bg-blue-50 rounded-2xl p-5 border-2 border-blue-200">
                    <p className="text-xl font-black text-gray-800">Appuyez sur :</p>
                    <div className="mt-3 bg-white rounded-xl p-4 border-2 border-blue-400 flex items-center gap-3 shadow-sm">
                      <span className="text-3xl">➕</span>
                      <p className="font-black text-blue-700 text-lg">"Sur l'écran d'accueil"</p>
                    </div>
                  </div>
                </div>

                <div className="flex gap-4 ml-6 pl-6 relative">
                  <div className="absolute -left-7 top-0 w-10 h-10 rounded-full bg-blue-500 flex items-center justify-center text-white font-black text-lg shadow-lg">4</div>
                  <div className="flex-1 bg-gradient-to-br from-blue-100 to-indigo-100 rounded-2xl p-6 border-2 border-blue-400">
                    <p className="text-xl font-black text-gray-800">Appuyez "Ajouter"</p>
                    <div className="mt-4 bg-white rounded-2xl p-5 text-center border-2 border-blue-300 shadow-inner">
                      <div className="text-5xl mb-2">🎉</div>
                      <p className="text-xl font-black text-blue-700">C'est terminé !</p>
                    </div>
                  </div>
                </div>
              </div>
            </div>

            {/* ===== GENERATE ICONS FOR PWABuilder ===== */}
            <div className="bg-white rounded-3xl shadow-xl overflow-hidden border-4 border-orange-400">
              <div className="bg-gradient-to-r from-orange-500 to-red-500 p-6 text-center">
                <div className="text-5xl mb-2">🎨</div>
                <h3 className="text-2xl font-black text-white">Générer les icônes PNG</h3>
                <p className="text-orange-100 mt-1">Nécessaire pour PWABuilder</p>
                <span className="inline-block mt-2 bg-yellow-400 text-yellow-900 text-sm font-black px-4 py-1.5 rounded-full">⚠️ FAITES CECI EN PREMIER</span>
              </div>
              <div className="p-6 space-y-4">
                <div className="bg-orange-50 rounded-xl p-4 border border-orange-200">
                  <p className="text-sm text-orange-800"><strong>Pourquoi ?</strong> PWABuilder exige des icônes en format PNG. Appuyez sur le bouton ci-dessous pour les générer et les sauvegarder sur votre téléphone.</p>
                </div>
                <button
                  onClick={() => {
                    // Generate 512x512 PNG icon using Canvas
                    const canvas = document.createElement('canvas');
                    canvas.width = 512;
                    canvas.height = 512;
                    const ctx = canvas.getContext('2d');
                    if (!ctx) return;
                    // Background gradient
                    const grad = ctx.createLinearGradient(0, 0, 512, 512);
                    grad.addColorStop(0, '#1e40af');
                    grad.addColorStop(1, '#4338ca');
                    ctx.fillStyle = grad;
                    ctx.beginPath();
                    ctx.roundRect(0, 0, 512, 512, 100);
                    ctx.fill();
                    // Chart bars
                    ctx.fillStyle = '#34d399';
                    ctx.beginPath(); ctx.roundRect(80, 120, 60, 130, 12); ctx.fill();
                    ctx.fillStyle = '#34d399';
                    ctx.beginPath(); ctx.roundRect(160, 80, 60, 170, 12); ctx.fill();
                    ctx.fillStyle = '#34d399';
                    ctx.beginPath(); ctx.roundRect(240, 140, 60, 110, 12); ctx.fill();
                    // Dollar circle
                    ctx.fillStyle = '#fbbf24';
                    ctx.beginPath(); ctx.arc(380, 150, 55, 0, Math.PI * 2); ctx.fill();
                    ctx.fillStyle = '#1e40af';
                    ctx.font = 'bold 55px Arial';
                    ctx.textAlign = 'center';
                    ctx.textBaseline = 'middle';
                    ctx.fillText('$', 380, 150);
                    // Truck body
                    ctx.fillStyle = 'rgba(255,255,255,0.9)';
                    ctx.beginPath(); ctx.roundRect(80, 280, 200, 120, 15); ctx.fill();
                    ctx.fillStyle = 'rgba(255,255,255,0.7)';
                    ctx.beginPath(); ctx.roundRect(290, 300, 100, 100, 10); ctx.fill();
                    // Wheels
                    ctx.fillStyle = 'white';
                    ctx.beginPath(); ctx.arc(160, 410, 25, 0, Math.PI * 2); ctx.fill();
                    ctx.fillStyle = '#1e40af';
                    ctx.beginPath(); ctx.arc(160, 410, 13, 0, Math.PI * 2); ctx.fill();
                    ctx.fillStyle = 'white';
                    ctx.beginPath(); ctx.arc(340, 410, 25, 0, Math.PI * 2); ctx.fill();
                    ctx.fillStyle = '#1e40af';
                    ctx.beginPath(); ctx.arc(340, 410, 13, 0, Math.PI * 2); ctx.fill();
                    // Convert to blob and share/download
                    canvas.toBlob(async (blob) => {
                      if (!blob) return;
                      const file = new File([blob], 'icon-512x512.png', { type: 'image/png' });
                      if (navigator.share && navigator.canShare && navigator.canShare({ files: [file] })) {
                        try {
                          await navigator.share({ files: [file], title: 'Icône GVM 512x512' });
                        } catch (e) {
                          if ((e as Error).name !== 'AbortError') {
                            const url = URL.createObjectURL(blob);
                            const a = document.createElement('a');
                            a.href = url; a.download = 'icon-512x512.png';
                            document.body.appendChild(a); a.click();
                            setTimeout(() => { document.body.removeChild(a); URL.revokeObjectURL(url); }, 3000);
                          }
                        }
                      } else {
                        const url = URL.createObjectURL(blob);
                        const a = document.createElement('a');
                        a.href = url; a.download = 'icon-512x512.png';
                        document.body.appendChild(a); a.click();
                        setTimeout(() => { document.body.removeChild(a); URL.revokeObjectURL(url); }, 3000);
                      }
                    }, 'image/png');
                  }}
                  className="w-full bg-gradient-to-r from-orange-500 to-red-500 hover:from-orange-600 hover:to-red-600 text-white rounded-2xl p-6 text-center transition shadow-xl group"
                >
                  <div className="text-5xl mb-3 group-hover:scale-110 transition">🎨</div>
                  <p className="text-2xl font-black">Générer l'icône PNG (512x512)</p>
                  <p className="text-orange-100 text-sm mt-2">Appuyez ici → Sauvegardez l'image sur votre téléphone</p>
                </button>

                <button
                  onClick={() => {
                    const canvas = document.createElement('canvas');
                    canvas.width = 192;
                    canvas.height = 192;
                    const ctx = canvas.getContext('2d');
                    if (!ctx) return;
                    const grad = ctx.createLinearGradient(0, 0, 192, 192);
                    grad.addColorStop(0, '#1e40af');
                    grad.addColorStop(1, '#4338ca');
                    ctx.fillStyle = grad;
                    ctx.beginPath(); ctx.roundRect(0, 0, 192, 192, 40); ctx.fill();
                    ctx.fillStyle = '#34d399';
                    ctx.beginPath(); ctx.roundRect(30, 45, 25, 50, 5); ctx.fill();
                    ctx.beginPath(); ctx.roundRect(62, 30, 25, 65, 5); ctx.fill();
                    ctx.beginPath(); ctx.roundRect(94, 50, 25, 45, 5); ctx.fill();
                    ctx.fillStyle = '#fbbf24';
                    ctx.beginPath(); ctx.arc(148, 55, 22, 0, Math.PI * 2); ctx.fill();
                    ctx.fillStyle = '#1e40af';
                    ctx.font = 'bold 22px Arial';
                    ctx.textAlign = 'center';
                    ctx.textBaseline = 'middle';
                    ctx.fillText('$', 148, 55);
                    ctx.fillStyle = 'rgba(255,255,255,0.9)';
                    ctx.beginPath(); ctx.roundRect(30, 105, 80, 45, 6); ctx.fill();
                    ctx.fillStyle = 'rgba(255,255,255,0.7)';
                    ctx.beginPath(); ctx.roundRect(115, 112, 40, 38, 4); ctx.fill();
                    ctx.fillStyle = 'white';
                    ctx.beginPath(); ctx.arc(60, 155, 10, 0, Math.PI * 2); ctx.fill();
                    ctx.fillStyle = '#1e40af';
                    ctx.beginPath(); ctx.arc(60, 155, 5, 0, Math.PI * 2); ctx.fill();
                    ctx.fillStyle = 'white';
                    ctx.beginPath(); ctx.arc(135, 155, 10, 0, Math.PI * 2); ctx.fill();
                    ctx.fillStyle = '#1e40af';
                    ctx.beginPath(); ctx.arc(135, 155, 5, 0, Math.PI * 2); ctx.fill();
                    canvas.toBlob(async (blob) => {
                      if (!blob) return;
                      const file = new File([blob], 'icon-192x192.png', { type: 'image/png' });
                      if (navigator.share && navigator.canShare && navigator.canShare({ files: [file] })) {
                        try { await navigator.share({ files: [file], title: 'Icône GVM 192x192' }); } catch { /* */ }
                      } else {
                        const url = URL.createObjectURL(blob);
                        const a = document.createElement('a');
                        a.href = url; a.download = 'icon-192x192.png';
                        document.body.appendChild(a); a.click();
                        setTimeout(() => { document.body.removeChild(a); URL.revokeObjectURL(url); }, 3000);
                      }
                    }, 'image/png');
                  }}
                  className="w-full bg-gradient-to-r from-blue-500 to-indigo-500 hover:from-blue-600 hover:to-indigo-600 text-white rounded-2xl p-5 text-center transition shadow-lg group"
                >
                  <div className="text-4xl mb-2 group-hover:scale-110 transition">🖼️</div>
                  <p className="text-xl font-black">Générer l'icône PNG (192x192)</p>
                  <p className="text-blue-100 text-sm mt-1">Taille petite pour les notifications</p>
                </button>
              </div>
            </div>

            {/* ===== PWABuilder DETAILED GUIDE ===== */}
            <div className="bg-white rounded-3xl shadow-xl overflow-hidden border-4 border-violet-400">
              <div className="bg-gradient-to-r from-violet-600 to-purple-700 p-6 text-center">
                <div className="text-5xl mb-2">🏪</div>
                <h3 className="text-2xl font-black text-white">PWABuilder — Guide détaillé</h3>
                <p className="text-violet-200 mt-1">Créer un APK professionnel</p>
              </div>
              <div className="p-6 space-y-4">
                <div className="bg-yellow-50 rounded-xl p-4 border-2 border-yellow-300">
                  <p className="font-bold text-yellow-800 mb-1">⚠️ "Your PWA is not store ready" ?</p>
                  <p className="text-sm text-yellow-700">Ce message apparaît car PWABuilder exige des icônes PNG. Suivez ces étapes pour résoudre le problème :</p>
                </div>

                <div className="space-y-3">
                  <div className="flex gap-3 items-start">
                    <div className="w-10 h-10 rounded-full bg-violet-500 flex items-center justify-center text-white font-black flex-shrink-0">1</div>
                    <div className="flex-1 bg-violet-50 rounded-xl p-4 border border-violet-200">
                      <p className="font-bold text-gray-800">Générez les icônes PNG ⬆️</p>
                      <p className="text-sm text-gray-600 mt-1">Utilisez les boutons ci-dessus pour créer les 2 icônes (512x512 et 192x192) et sauvegardez-les sur votre téléphone</p>
                    </div>
                  </div>

                  <div className="flex gap-3 items-start">
                    <div className="w-10 h-10 rounded-full bg-violet-500 flex items-center justify-center text-white font-black flex-shrink-0">2</div>
                    <div className="flex-1 bg-violet-50 rounded-xl p-4 border border-violet-200">
                      <p className="font-bold text-gray-800">Ouvrez PWABuilder.com</p>
                      <a href="https://www.pwabuilder.com" target="_blank" rel="noopener noreferrer" className="inline-block mt-2 bg-violet-600 text-white px-5 py-2 rounded-lg font-bold text-sm hover:bg-violet-700 transition">
                        🔗 Ouvrir PWABuilder.com →
                      </a>
                    </div>
                  </div>

                  <div className="flex gap-3 items-start">
                    <div className="w-10 h-10 rounded-full bg-violet-500 flex items-center justify-center text-white font-black flex-shrink-0">3</div>
                    <div className="flex-1 bg-violet-50 rounded-xl p-4 border border-violet-200">
                      <p className="font-bold text-gray-800">Collez le lien de votre app</p>
                      <div className="mt-2 bg-white rounded-lg p-3 border border-violet-300 font-mono text-violet-700 break-all text-sm">
                        {window.location.origin}
                      </div>
                      <button onClick={() => navigator.clipboard?.writeText(window.location.origin)} className="mt-2 bg-violet-100 text-violet-700 px-4 py-1.5 rounded-lg text-sm font-bold">📋 Copier</button>
                    </div>
                  </div>

                  <div className="flex gap-3 items-start">
                    <div className="w-10 h-10 rounded-full bg-violet-500 flex items-center justify-center text-white font-black flex-shrink-0">4</div>
                    <div className="flex-1 bg-violet-50 rounded-xl p-4 border border-violet-200">
                      <p className="font-bold text-gray-800">Appuyez "Start"</p>
                      <p className="text-sm text-gray-600 mt-1">PWABuilder analysera votre site</p>
                    </div>
                  </div>

                  <div className="flex gap-3 items-start">
                    <div className="w-10 h-10 rounded-full bg-orange-500 flex items-center justify-center text-white font-black flex-shrink-0">5</div>
                    <div className="flex-1 bg-orange-50 rounded-xl p-4 border-2 border-orange-300">
                      <p className="font-bold text-orange-800">🔧 Corrigez les "Action Items"</p>
                      <p className="text-sm text-gray-600 mt-1">Si vous voyez des erreurs d'icônes :</p>
                      <ul className="mt-2 text-sm text-gray-700 space-y-1">
                        <li>→ Appuyez sur <strong>"Edit Your Manifest"</strong></li>
                        <li>→ Allez dans la section <strong>"Icons"</strong></li>
                        <li>→ Appuyez <strong>"Upload"</strong></li>
                        <li>→ Choisissez l'icône <strong>icon-512x512.png</strong></li>
                        <li>→ PWABuilder créera automatiquement toutes les tailles !</li>
                      </ul>
                    </div>
                  </div>

                  <div className="flex gap-3 items-start">
                    <div className="w-10 h-10 rounded-full bg-violet-500 flex items-center justify-center text-white font-black flex-shrink-0">6</div>
                    <div className="flex-1 bg-violet-50 rounded-xl p-4 border border-violet-200">
                      <p className="font-bold text-gray-800">Appuyez "Package For Stores"</p>
                      <p className="text-sm text-gray-600 mt-1">Puis choisissez <strong>"Android"</strong></p>
                    </div>
                  </div>

                  <div className="flex gap-3 items-start">
                    <div className="w-10 h-10 rounded-full bg-green-500 flex items-center justify-center text-white font-black flex-shrink-0">7</div>
                    <div className="flex-1 bg-green-50 rounded-xl p-4 border-2 border-green-300">
                      <p className="font-bold text-green-800">✅ Téléchargez l'APK !</p>
                      <p className="text-sm text-gray-600 mt-1">Appuyez "Download" → Installez le fichier APK sur votre téléphone</p>
                    </div>
                  </div>
                </div>
              </div>
            </div>

            {/* ===== APK METHODS - ALL OPTIONS ===== */}
            <div className="bg-white rounded-3xl shadow-xl overflow-hidden border-4 border-indigo-400">
              <div className="bg-gradient-to-r from-indigo-600 to-purple-700 p-6 text-center">
                <div className="text-5xl mb-2">📦</div>
                <h3 className="text-2xl font-black text-white">Créer un fichier APK</h3>
                <p className="text-indigo-200 mt-1">6 sites gratuits — Depuis votre téléphone</p>
              </div>

              <div className="p-6 space-y-5">
                {/* Step 1: URL Copy */}
                <div className="bg-gradient-to-r from-blue-500 to-indigo-600 rounded-2xl p-5 text-white text-center shadow-lg">
                  <p className="font-black text-xl mb-3">📋 الخطوة 1 : انسخ هذا الرابط</p>
                  <p className="font-bold text-lg mb-3">Étape 1 : Copiez ce lien</p>
                  <div className="bg-white/20 rounded-xl p-4 font-mono text-white break-all text-sm mb-3 border border-white/30">
                    {window.location.origin}
                  </div>
                  <button
                    onClick={() => {
                      navigator.clipboard?.writeText(window.location.origin);
                      alert('✅ Lien copié !');
                    }}
                    className="bg-white text-indigo-700 px-8 py-4 rounded-xl font-black text-xl hover:bg-indigo-50 transition shadow-lg w-full"
                  >
                    📋 COPIER LE LIEN
                  </button>
                </div>

                {/* Step 2: Choose a site */}
                <div className="text-center">
                  <p className="font-black text-xl text-gray-800 mb-1">الخطوة 2 : اختر موقعاً</p>
                  <p className="font-bold text-lg text-gray-600 mb-4">Étape 2 : Choisissez un site ci-dessous</p>
                </div>

                {/* Option 1: Median.co */}
                <a href="https://median.co/convert" target="_blank" rel="noopener noreferrer" 
                   className="block bg-gradient-to-r from-emerald-500 to-green-600 rounded-2xl p-5 text-white shadow-xl relative overflow-hidden hover:shadow-2xl transition group">
                  <div className="absolute top-0 right-0 bg-yellow-400 text-yellow-900 text-xs font-black px-4 py-1.5 rounded-bl-xl">⭐ الأفضل</div>
                  <div className="flex items-center gap-4 mb-3">
                    <div className="w-16 h-16 bg-white/20 rounded-2xl flex items-center justify-center text-3xl group-hover:scale-110 transition">🥇</div>
                    <div className="flex-1">
                      <p className="text-2xl font-black">Median.co</p>
                      <p className="text-emerald-100 text-sm mt-1">الأسهل والأسرع — مجاني</p>
                    </div>
                  </div>
                  <div className="bg-black/20 rounded-xl p-4 space-y-2 text-sm">
                    <p>1️⃣ الصق الرابط المنسوخ</p>
                    <p>2️⃣ اضغط <strong>"Convert to App"</strong></p>
                    <p>3️⃣ اختر <strong>Android</strong></p>
                    <p>4️⃣ حمّل ملف APK مجاناً</p>
                  </div>
                  <div className="mt-3 bg-white text-emerald-700 rounded-xl py-3 text-center font-black text-lg">
                    فتح Median.co ↗
                  </div>
                </a>

                {/* Option 2: AnyApp */}
                <a href="https://anyapp.in" target="_blank" rel="noopener noreferrer"
                   className="block bg-gradient-to-r from-blue-500 to-cyan-600 rounded-2xl p-5 text-white shadow-xl hover:shadow-2xl transition group">
                  <div className="flex items-center gap-4 mb-3">
                    <div className="w-16 h-16 bg-white/20 rounded-2xl flex items-center justify-center text-3xl group-hover:scale-110 transition">🥈</div>
                    <div className="flex-1">
                      <p className="text-2xl font-black">AnyApp.in</p>
                      <p className="text-blue-100 text-sm mt-1">بسيط جداً — مجاني</p>
                    </div>
                  </div>
                  <div className="bg-black/20 rounded-xl p-4 space-y-2 text-sm">
                    <p>1️⃣ الصق الرابط</p>
                    <p>2️⃣ اكتب اسم التطبيق</p>
                    <p>3️⃣ اضغط <strong>"Create App"</strong></p>
                    <p>4️⃣ حمّل APK</p>
                  </div>
                  <div className="mt-3 bg-white text-blue-700 rounded-xl py-3 text-center font-black text-lg">
                    فتح AnyApp.in ↗
                  </div>
                </a>

                {/* Option 3: Web2APK */}
                <a href="https://web2apk.com" target="_blank" rel="noopener noreferrer"
                   className="block bg-gradient-to-r from-purple-500 to-violet-600 rounded-2xl p-5 text-white shadow-xl hover:shadow-2xl transition group">
                  <div className="flex items-center gap-4 mb-3">
                    <div className="w-16 h-16 bg-white/20 rounded-2xl flex items-center justify-center text-3xl group-hover:scale-110 transition">🥉</div>
                    <div className="flex-1">
                      <p className="text-2xl font-black">Web2APK.com</p>
                      <p className="text-purple-100 text-sm mt-1">سريع وبسيط — مجاني</p>
                    </div>
                  </div>
                  <div className="bg-black/20 rounded-xl p-4 space-y-2 text-sm">
                    <p>1️⃣ اكتب اسم التطبيق والرابط</p>
                    <p>2️⃣ اضغط <strong>"Create APK"</strong></p>
                    <p>3️⃣ انتظر 30 ثانية</p>
                    <p>4️⃣ حمّل الملف</p>
                  </div>
                  <div className="mt-3 bg-white text-purple-700 rounded-xl py-3 text-center font-black text-lg">
                    فتح Web2APK.com ↗
                  </div>
                </a>

                {/* More options collapsed */}
                <div className="border-t-2 border-gray-100 pt-4">
                  <p className="text-center font-bold text-gray-500 text-sm mb-4">مواقع أخرى إضافية :</p>
                  <div className="grid grid-cols-3 gap-3">
                    <a href="https://www.appsgeyser.com" target="_blank" rel="noopener noreferrer" className="bg-orange-50 hover:bg-orange-100 border-2 border-orange-200 rounded-xl p-4 text-center transition">
                      <span className="text-3xl block mb-2">🌍</span>
                      <p className="font-black text-orange-800 text-sm">AppsGeyser</p>
                      <p className="text-xs text-orange-500 mt-1">مشهور</p>
                    </a>
                    <a href="https://www.webintoapp.com" target="_blank" rel="noopener noreferrer" className="bg-teal-50 hover:bg-teal-100 border-2 border-teal-200 rounded-xl p-4 text-center transition">
                      <span className="text-3xl block mb-2">📱</span>
                      <p className="font-black text-teal-800 text-sm">WebIntoApp</p>
                      <p className="text-xs text-teal-500 mt-1">سهل</p>
                    </a>
                    <a href="https://www.pwabuilder.com" target="_blank" rel="noopener noreferrer" className="bg-violet-50 hover:bg-violet-100 border-2 border-violet-200 rounded-xl p-4 text-center transition">
                      <span className="text-3xl block mb-2">📦</span>
                      <p className="font-black text-violet-800 text-sm">PWABuilder</p>
                      <p className="text-xs text-violet-500 mt-1">متقدم</p>
                    </a>
                  </div>
                </div>

                {/* Step 3: After download */}
                <div className="bg-gray-900 rounded-2xl p-6 text-white">
                  <p className="font-black text-xl mb-1 text-center">الخطوة 3 : ثبّت الملف</p>
                  <p className="font-bold text-lg mb-5 text-center text-gray-300">Étape 3 : Installez le fichier</p>
                  <div className="space-y-4">
                    <div className="flex items-center gap-4">
                      <div className="w-12 h-12 rounded-full bg-yellow-500 flex items-center justify-center font-black text-lg flex-shrink-0">1</div>
                      <div>
                        <p className="font-bold text-lg">افتح الملف</p>
                        <p className="text-sm text-gray-400">Ouvrez le fichier <span className="font-black text-yellow-400">.apk</span> téléchargé</p>
                      </div>
                    </div>
                    <div className="flex items-center gap-4">
                      <div className="w-12 h-12 rounded-full bg-orange-500 flex items-center justify-center font-black text-lg flex-shrink-0">2</div>
                      <div>
                        <p className="font-bold text-lg">اسمح بالتثبيت</p>
                        <p className="text-sm text-gray-400">Autorisez <span className="font-black text-yellow-400">"Sources inconnues"</span> si demandé</p>
                      </div>
                    </div>
                    <div className="flex items-center gap-4">
                      <div className="w-12 h-12 rounded-full bg-green-500 flex items-center justify-center font-black text-lg flex-shrink-0">✓</div>
                      <div>
                        <p className="font-bold text-lg">اضغط "تثبيت"</p>
                        <p className="text-sm text-gray-400">Appuyez sur <span className="font-black text-green-400">"Installer"</span> ✅</p>
                      </div>
                    </div>
                  </div>
                </div>

                {/* Troubleshooting */}
                <div className="bg-amber-50 rounded-2xl p-5 border-2 border-amber-300">
                  <p className="font-black text-amber-800 text-lg mb-3 text-center">⚠️ إذا لم ينجح موقع معين</p>
                  <div className="space-y-2 text-sm text-amber-700">
                    <p>• جرّب موقعاً آخر من القائمة أعلاه</p>
                    <p>• تأكد أن الرابط المنسوخ صحيح</p>
                    <p>• استخدم متصفح <strong>Chrome</strong> وليس متصفح آخر</p>
                    <p>• إذا ظهرت رسالة "Preview not available" — تجاهلها وحمّل الملف مباشرة</p>
                  </div>
                </div>
              </div>
            </div>

            {/* ===== FINAL RECOMMENDATION ===== */}
            <div className="bg-gradient-to-br from-green-500 to-emerald-600 rounded-3xl p-8 text-white text-center shadow-xl">
              <div className="text-6xl mb-4">💡</div>
              <h3 className="text-2xl font-black mb-3">Le plus simple ?</h3>
              <div className="bg-white/20 rounded-2xl p-5 max-w-md mx-auto">
                <p className="text-lg font-bold">
                  Ouvrez cette page dans <span className="text-yellow-300 text-xl font-black">Chrome</span>
                </p>
                <p className="text-lg mt-2">
                  → Appuyez sur <span className="text-yellow-300 text-xl font-black">⋮</span>
                </p>
                <p className="text-lg mt-2">
                  → <span className="text-yellow-300 text-xl font-black">"Installer l'application"</span>
                </p>
              </div>
              <p className="text-green-200 mt-4">C'est tout ! 30 secondes maximum ⏱️</p>
            </div>
          </div>
        )}
      </main>

      {/* ===== FOOTER ===== */}
      <footer className="bg-white border-t border-gray-200 mt-auto">
        <div className="max-w-7xl mx-auto py-4 px-4 sm:px-6 lg:px-8">
          <p className="text-center text-xs text-gray-400">
            © {new Date().getFullYear()} — Application de Gestion des Vendeurs Mobiles
          </p>
        </div>
      </footer>

      {/* ==================== MODALS ==================== */}

      {/* --- Salesman Add/Edit Modal --- */}
      {(modal === 'addSalesman' || modal === 'editSalesman') && (
        <Modal title={modal === 'addSalesman' ? 'Ajouter un vendeur' : 'Modifier le vendeur'} onClose={() => setModal('none')}>
          <div className="space-y-4">
            <Field label="Nom complet *" value={salesmanForm.name} onChange={v => setSalesmanForm({ ...salesmanForm, name: v })} placeholder="Ex: Ahmed Benali" />
            <Field label="Téléphone *" value={salesmanForm.phone} onChange={v => setSalesmanForm({ ...salesmanForm, phone: v })} placeholder="Ex: 0555 123 456" />
            <Field label="Email" value={salesmanForm.email} onChange={v => setSalesmanForm({ ...salesmanForm, email: v })} placeholder="Ex: ahmed@email.com" type="email" />
            <Field label="Zone / Secteur" value={salesmanForm.zone} onChange={v => setSalesmanForm({ ...salesmanForm, zone: v })} placeholder="Ex: Alger Centre" />
          </div>
          <div className="mt-6 flex justify-end gap-3">
            <BtnCancel onClick={() => setModal('none')} />
            <BtnSubmit label={modal === 'addSalesman' ? 'Ajouter' : 'Enregistrer'} onClick={modal === 'addSalesman' ? handleAddSalesman : handleEditSalesman} color="blue" />
          </div>
        </Modal>
      )}

      {/* --- Sale Add/Edit Modal --- */}
      {(modal === 'addSale' || modal === 'editSale') && (
        <Modal title={modal === 'addSale' ? '🛒 Ajouter une vente' : '✏️ Modifier la vente'} onClose={() => setModal('none')}>
          <div className="space-y-4">
            <div>
              <label className="block text-sm font-medium text-gray-700 mb-1">👤 Vendeur *</label>
              <select value={saleForm.salesmanId} onChange={e => setSaleForm({ ...saleForm, salesmanId: e.target.value })} className="w-full border border-gray-300 rounded-lg px-3 py-2.5 text-sm focus:ring-2 focus:ring-blue-500 focus:border-blue-500">
                <option value="">— Sélectionner un vendeur —</option>
                {salesmen.map(s => <option key={s.id} value={s.id}>{s.name}</option>)}
              </select>
            </div>
            <Field label="🏪 Client *" value={saleForm.customerName} onChange={v => setSaleForm({ ...saleForm, customerName: v })} placeholder="Nom du client" />
            <Field label="📅 Date *" value={saleForm.date} onChange={v => setSaleForm({ ...saleForm, date: v })} type="date" />
            <Field label="📦 Produits" value={saleForm.products} onChange={v => setSaleForm({ ...saleForm, products: v })} placeholder="Ex: Huile, Farine, Sucre" />

            {/* === AMOUNTS SECTION === */}
            <div className="bg-gradient-to-r from-blue-50 to-indigo-50 rounded-xl p-4 border-2 border-blue-200 space-y-4">
              <h4 className="font-bold text-blue-800 text-center text-lg flex items-center justify-center gap-2">💰 Détails du paiement</h4>
              
              {/* Paid Amount */}
              <div>
                <label className="block text-sm font-bold text-emerald-700 mb-1">💵 Montant payé (DA) — ما دفعه الزبون</label>
                <input
                  type="number"
                  min={0}
                  value={saleForm.paidAmount || ''}
                  onChange={e => {
                    const paid = parseFloat(e.target.value) || 0;
                    setSaleForm({ ...saleForm, paidAmount: paid, amount: paid + saleForm.unpaidAmount });
                  }}
                  placeholder="المبلغ الذي أحضره البائع"
                  className="w-full border-2 border-emerald-300 rounded-lg px-3 py-3 text-lg font-bold text-center text-emerald-700 focus:ring-2 focus:ring-emerald-500 focus:border-emerald-500 bg-emerald-50 transition"
                />
              </div>

              {/* Unpaid Amount (Debt) */}
              <div>
                <label className="block text-sm font-bold text-red-600 mb-1">📝 Montant impayé / Dette (DA) — المبلغ غير المدفوع</label>
                <input
                  type="number"
                  min={0}
                  value={saleForm.unpaidAmount || ''}
                  onChange={e => {
                    const unpaid = parseFloat(e.target.value) || 0;
                    setSaleForm({ ...saleForm, unpaidAmount: unpaid, amount: saleForm.paidAmount + unpaid });
                  }}
                  placeholder="مبلغ الدين"
                  className="w-full border-2 border-red-300 rounded-lg px-3 py-3 text-lg font-bold text-center text-red-600 focus:ring-2 focus:ring-red-500 focus:border-red-500 bg-red-50 transition"
                />
                {saleForm.unpaidAmount > 0 && (
                  <p className="text-xs text-amber-600 mt-1 font-medium bg-amber-50 rounded-lg px-3 py-1.5 border border-amber-200">
                    ⚠️ Ce montant sera automatiquement ajouté aux dettes du client "{saleForm.customerName || '...'}"
                  </p>
                )}
              </div>

              {/* Separator */}
              <div className="border-t-2 border-blue-300 pt-3"></div>

              {/* Total Amount (Auto-calculated) */}
              <div className="bg-gradient-to-r from-blue-600 to-indigo-700 rounded-xl p-4 text-white text-center shadow-lg">
                <p className="text-sm text-blue-200 mb-1">المبلغ الإجمالي — Montant total</p>
                <p className="text-3xl font-black">{fmt((saleForm.paidAmount || 0) + (saleForm.unpaidAmount || 0))}</p>
                <div className="flex justify-center gap-4 mt-2 text-xs text-blue-200">
                  <span>💵 Payé: {fmt(saleForm.paidAmount || 0)}</span>
                  <span>+</span>
                  <span>📝 Impayé: {fmt(saleForm.unpaidAmount || 0)}</span>
                </div>
              </div>
            </div>

            <div>
              <label className="block text-sm font-medium text-gray-700 mb-1">💳 Mode de paiement</label>
              <select value={saleForm.paymentMethod} onChange={e => setSaleForm({ ...saleForm, paymentMethod: e.target.value as Sale['paymentMethod'] })} className="w-full border border-gray-300 rounded-lg px-3 py-2.5 text-sm focus:ring-2 focus:ring-blue-500 focus:border-blue-500">
                <option value="cash">💵 Espèces</option>
                <option value="credit">📝 Crédit (à crédit)</option>
                <option value="check">🏦 Chèque</option>
              </select>
            </div>
            <Field label="📝 Notes" value={saleForm.notes} onChange={v => setSaleForm({ ...saleForm, notes: v })} placeholder="Remarques optionnelles" />
          </div>
          <div className="mt-6 flex justify-end gap-3">
            <BtnCancel onClick={() => setModal('none')} />
            <BtnSubmit label={modal === 'addSale' ? 'Ajouter la vente' : 'Enregistrer'} onClick={modal === 'addSale' ? handleAddSale : handleEditSale} color="emerald" />
          </div>
        </Modal>
      )}

      {/* --- Debt Add/Edit Modal --- */}
      {(modal === 'addDebt' || modal === 'editDebt') && (
        <Modal title={modal === 'addDebt' ? 'Ajouter une dette' : 'Modifier la dette'} onClose={() => setModal('none')}>
          <div className="space-y-4">
            <div>
              <label className="block text-sm font-medium text-gray-700 mb-1">Vendeur *</label>
              <select value={debtForm.salesmanId} onChange={e => setDebtForm({ ...debtForm, salesmanId: e.target.value })} className="w-full border border-gray-300 rounded-lg px-3 py-2.5 text-sm focus:ring-2 focus:ring-blue-500 focus:border-blue-500">
                <option value="">— Sélectionner un vendeur —</option>
                {salesmen.map(s => <option key={s.id} value={s.id}>{s.name}</option>)}
              </select>
            </div>
            <Field label="Nom du client *" value={debtForm.customerName} onChange={v => setDebtForm({ ...debtForm, customerName: v })} placeholder="Nom du client" />
            <Field label="Description" value={debtForm.description} onChange={v => setDebtForm({ ...debtForm, description: v })} placeholder="Description de la dette" />
            <FieldNumber label="Montant total (DA) *" value={debtForm.amount} onChange={v => setDebtForm({ ...debtForm, amount: v })} />
            {modal === 'addDebt' && (
              <FieldNumber label="Montant déjà payé (DA)" value={debtForm.amountPaid} onChange={v => setDebtForm({ ...debtForm, amountPaid: v })} />
            )}
            <Field label="Date" value={debtForm.date} onChange={v => setDebtForm({ ...debtForm, date: v })} type="date" />
            <Field label="Date d'échéance *" value={debtForm.dueDate} onChange={v => setDebtForm({ ...debtForm, dueDate: v })} type="date" />
          </div>
          <div className="mt-6 flex justify-end gap-3">
            <BtnCancel onClick={() => setModal('none')} />
            <BtnSubmit label={modal === 'addDebt' ? 'Ajouter' : 'Enregistrer'} onClick={modal === 'addDebt' ? handleAddDebt : handleEditDebt} color="amber" />
          </div>
        </Modal>
      )}

      {/* --- Pay Debt Modal --- */}
      {modal === 'payDebt' && payDebtTarget && (
        <Modal title="💰 Effectuer un paiement" onClose={() => setModal('none')}>
          <div className="space-y-5">
            {/* Debt Info Summary */}
            <div className="bg-gradient-to-r from-blue-50 to-indigo-50 rounded-xl p-4 border border-blue-200">
              <div className="flex items-center gap-3 mb-3">
                <div className="w-12 h-12 rounded-full bg-blue-500 flex items-center justify-center text-white font-bold">
                  {payDebtTarget.customerName.split(' ').map(w => w[0]).join('').slice(0, 2).toUpperCase()}
                </div>
                <div>
                  <p className="font-bold text-gray-800 text-lg">{payDebtTarget.customerName}</p>
                  <p className="text-sm text-gray-500">{getSalesmanName(payDebtTarget.salesmanId)} · {payDebtTarget.description}</p>
                </div>
              </div>
              <div className="grid grid-cols-3 gap-2">
                <div className="bg-white rounded-lg p-2.5 text-center">
                  <p className="text-xs text-gray-500">Total</p>
                  <p className="font-bold text-gray-800">{fmt(payDebtTarget.amount)}</p>
                </div>
                <div className="bg-white rounded-lg p-2.5 text-center">
                  <p className="text-xs text-gray-500">Déjà payé</p>
                  <p className="font-bold text-emerald-600">{fmt(payDebtTarget.amountPaid)}</p>
                </div>
                <div className="bg-white rounded-lg p-2.5 text-center">
                  <p className="text-xs text-gray-500">Reste</p>
                  <p className="font-bold text-red-600">{fmt(payDebtTarget.amount - payDebtTarget.amountPaid)}</p>
                </div>
              </div>
              {/* Progress */}
              <div className="mt-3">
                <div className="w-full bg-gray-200 rounded-full h-2.5">
                  <div className="bg-blue-500 h-2.5 rounded-full transition-all" style={{ width: `${(payDebtTarget.amountPaid / payDebtTarget.amount * 100)}%` }}></div>
                </div>
                <p className="text-xs text-gray-500 text-right mt-1">{(payDebtTarget.amountPaid / payDebtTarget.amount * 100).toFixed(1)}% payé</p>
              </div>
            </div>

            {/* Payment Form */}
            <div className="bg-emerald-50 rounded-xl p-4 border border-emerald-200">
              <h4 className="font-semibold text-emerald-800 mb-3 flex items-center gap-2">
                <svg className="w-5 h-5" fill="none" stroke="currentColor" viewBox="0 0 24 24"><path strokeLinecap="round" strokeLinejoin="round" strokeWidth={2} d="M12 6v6m0 0v6m0-6h6m-6 0H6"/></svg>
                Nouveau versement
              </h4>
              <div className="space-y-3">
                <div>
                  <label className="block text-sm font-medium text-gray-700 mb-1">
                    Montant à payer (DA) * <span className="text-xs text-gray-400">(Max: {fmt(payDebtTarget.amount - payDebtTarget.amountPaid)})</span>
                  </label>
                  <input
                    type="number"
                    min={1}
                    max={payDebtTarget.amount - payDebtTarget.amountPaid}
                    value={paymentAmount || ''}
                    onChange={e => {
                      const val = parseFloat(e.target.value) || 0;
                      setPaymentAmount(Math.min(val, payDebtTarget.amount - payDebtTarget.amountPaid));
                    }}
                    placeholder={`Saisissez le montant (max ${fmt(payDebtTarget.amount - payDebtTarget.amountPaid)})`}
                    className="w-full border border-gray-300 rounded-lg px-3 py-3 text-lg font-bold text-center focus:ring-2 focus:ring-emerald-500 focus:border-emerald-500 transition"
                  />
                </div>
                {/* Quick amount buttons */}
                <div className="flex flex-wrap gap-2">
                  <span className="text-xs text-gray-500 self-center">Montants rapides :</span>
                  {[1000, 5000, 10000, 20000].filter(v => v <= (payDebtTarget.amount - payDebtTarget.amountPaid)).map(amount => (
                    <button
                      key={amount}
                      onClick={() => setPaymentAmount(amount)}
                      className={`text-xs px-3 py-1.5 rounded-lg font-medium transition ${
                        paymentAmount === amount ? 'bg-emerald-600 text-white' : 'bg-white border border-gray-300 text-gray-600 hover:bg-emerald-50 hover:border-emerald-300'
                      }`}
                    >
                      {fmt(amount)}
                    </button>
                  ))}
                  <button
                    onClick={() => setPaymentAmount(payDebtTarget.amount - payDebtTarget.amountPaid)}
                    className={`text-xs px-3 py-1.5 rounded-lg font-medium transition ${
                      paymentAmount === (payDebtTarget.amount - payDebtTarget.amountPaid) ? 'bg-emerald-600 text-white' : 'bg-white border border-gray-300 text-gray-600 hover:bg-emerald-50 hover:border-emerald-300'
                    }`}
                  >
                    Tout payer
                  </button>
                </div>
                <Field label="Date du paiement *" value={paymentDate} onChange={v => setPaymentDate(v)} type="date" />
                <Field label="Note (optionnelle)" value={paymentNote} onChange={v => setPaymentNote(v)} placeholder="Ex: Versement en espèces" />
              </div>
            </div>

            {/* Preview after payment */}
            {paymentAmount > 0 && (
              <div className="bg-gray-50 rounded-xl p-4 border border-gray-200">
                <h4 className="font-semibold text-gray-700 mb-2">📊 Aperçu après paiement</h4>
                <div className="grid grid-cols-2 gap-3">
                  <div className="text-center">
                    <p className="text-xs text-gray-500">Nouveau montant payé</p>
                    <p className="font-bold text-emerald-600 text-lg">{fmt(payDebtTarget.amountPaid + paymentAmount)}</p>
                  </div>
                  <div className="text-center">
                    <p className="text-xs text-gray-500">Nouveau reste</p>
                    <p className="font-bold text-red-600 text-lg">{fmt(payDebtTarget.amount - payDebtTarget.amountPaid - paymentAmount)}</p>
                  </div>
                </div>
                <div className="mt-2">
                  <div className="w-full bg-gray-200 rounded-full h-2.5">
                    <div className="bg-emerald-500 h-2.5 rounded-full transition-all" style={{ width: `${((payDebtTarget.amountPaid + paymentAmount) / payDebtTarget.amount * 100)}%` }}></div>
                  </div>
                  <p className="text-xs text-gray-500 text-right mt-1">{((payDebtTarget.amountPaid + paymentAmount) / payDebtTarget.amount * 100).toFixed(1)}% payé</p>
                </div>
                {(payDebtTarget.amountPaid + paymentAmount) >= payDebtTarget.amount && (
                  <div className="mt-3 bg-green-100 border border-green-300 rounded-lg p-2 text-center">
                    <p className="text-sm font-bold text-green-700">✅ Cette dette sera entièrement soldée !</p>
                  </div>
                )}
              </div>
            )}
          </div>
          <div className="mt-6 flex justify-end gap-3">
            <BtnCancel onClick={() => setModal('none')} />
            <button
              onClick={handlePayDebt}
              disabled={paymentAmount <= 0}
              className={`px-5 py-2.5 text-white rounded-lg text-sm font-medium shadow transition focus:ring-2 focus:ring-offset-2 flex items-center gap-2 ${
                paymentAmount > 0 ? 'bg-emerald-600 hover:bg-emerald-700 focus:ring-emerald-500' : 'bg-gray-300 cursor-not-allowed'
              }`}
            >
              <IconMoney /> Confirmer le paiement de {paymentAmount > 0 ? fmt(paymentAmount) : '0 DA'}
            </button>
          </div>
        </Modal>
      )}

      {/* --- Payment History Modal --- */}
      {modal === 'paymentHistory' && historyDebtTarget && (
        <Modal title="📋 Historique des paiements" onClose={() => setModal('none')}>
          <div className="space-y-4">
            {/* Debt Info */}
            <div className="bg-gray-50 rounded-xl p-4 border border-gray-200">
              <div className="flex items-center gap-3">
                <div className={`w-10 h-10 rounded-full flex items-center justify-center text-white font-bold text-sm ${
                  historyDebtTarget.status === 'paid' ? 'bg-green-500' : historyDebtTarget.status === 'partial' ? 'bg-blue-500' : 'bg-amber-500'
                }`}>
                  {historyDebtTarget.customerName.split(' ').map(w => w[0]).join('').slice(0, 2).toUpperCase()}
                </div>
                <div>
                  <p className="font-bold text-gray-800">{historyDebtTarget.customerName}</p>
                  <p className="text-xs text-gray-500">{historyDebtTarget.description}</p>
                </div>
              </div>
              <div className="grid grid-cols-3 gap-2 mt-3">
                <div className="text-center bg-white rounded-lg p-2">
                  <p className="text-xs text-gray-500">Total</p>
                  <p className="font-bold text-gray-800">{fmt(historyDebtTarget.amount)}</p>
                </div>
                <div className="text-center bg-white rounded-lg p-2">
                  <p className="text-xs text-gray-500">Payé</p>
                  <p className="font-bold text-emerald-600">{fmt(historyDebtTarget.amountPaid)}</p>
                </div>
                <div className="text-center bg-white rounded-lg p-2">
                  <p className="text-xs text-gray-500">Reste</p>
                  <p className="font-bold text-red-600">{fmt(historyDebtTarget.amount - historyDebtTarget.amountPaid)}</p>
                </div>
              </div>
            </div>

            {/* Payments List */}
            <div>
              <h4 className="font-semibold text-gray-700 mb-3">Liste des versements</h4>
              {getDebtPayments(historyDebtTarget.id).length === 0 ? (
                <div className="bg-yellow-50 border border-yellow-200 rounded-lg p-4 text-center">
                  <p className="text-sm text-yellow-700">Aucun versement enregistré pour cette dette.</p>
                </div>
              ) : (
                <div className="space-y-2">
                  {getDebtPayments(historyDebtTarget.id).map((p, index) => {
                    const paymentList = getDebtPayments(historyDebtTarget.id);
                    const totalCount = paymentList.length;
                    return (
                      <div key={p.id} className="flex items-center gap-3 bg-white border border-gray-200 rounded-lg p-3 hover:bg-gray-50 transition">
                        <div className="w-9 h-9 rounded-full bg-emerald-100 flex items-center justify-center text-emerald-700 font-bold text-sm flex-shrink-0">
                          {totalCount - index}
                        </div>
                        <div className="flex-1 min-w-0">
                          <div className="flex items-center justify-between">
                            <p className="font-bold text-emerald-700">{fmt(p.amount)}</p>
                            <p className="text-xs text-gray-400">{new Date(p.date).toLocaleDateString('fr-FR')}</p>
                          </div>
                          <p className="text-xs text-gray-500 truncate">{p.note}</p>
                        </div>
                      </div>
                    );
                  })}
                  {/* Total Paid */}
                  <div className="mt-3 pt-3 border-t-2 border-gray-200">
                    <div className="flex justify-between items-center">
                      <span className="font-semibold text-gray-700">Total versé :</span>
                      <span className="text-lg font-bold text-emerald-700">{fmt(getDebtPayments(historyDebtTarget.id).reduce((a, p) => a + p.amount, 0))}</span>
                    </div>
                  </div>
                </div>
              )}
            </div>
          </div>
          <div className="mt-6 flex justify-end gap-3">
            {historyDebtTarget.status !== 'paid' && (
              <button
                onClick={() => {
                  const debt = historyDebtTarget;
                  setModal('none');
                  setTimeout(() => openPayModal(debt), 100);
                }}
                className="px-4 py-2.5 bg-emerald-600 hover:bg-emerald-700 text-white rounded-lg text-sm font-medium shadow transition flex items-center gap-2"
              >
                <IconMoney /> Nouveau paiement
              </button>
            )}
            <BtnCancel onClick={() => setModal('none')} />
          </div>
        </Modal>
      )}

      {/* --- Salesman Profile Modal --- */}
      {modal === 'salesmanProfile' && profileSalesman && (
        <Modal title={`👤 Profil — ${profileSalesman.name}`} onClose={() => setModal('none')}>
          <div className="space-y-4">
            {/* Info */}
            <div className="flex items-center gap-4 bg-gradient-to-r from-blue-50 to-indigo-50 rounded-xl p-4 border border-blue-200">
              <div className="w-16 h-16 rounded-full bg-gradient-to-br from-blue-500 to-indigo-600 flex items-center justify-center text-white font-black text-xl shadow-lg">
                {profileSalesman.name.split(' ').map(w => w[0]).join('').slice(0, 2)}
              </div>
              <div>
                <p className="text-xl font-black text-gray-800">{profileSalesman.name}</p>
                <p className="text-sm text-gray-500">📍 {profileSalesman.zone}</p>
                <p className="text-sm text-gray-500">📱 {profileSalesman.phone} · 📧 {profileSalesman.email || '—'}</p>
              </div>
            </div>
            {/* Stats */}
            <div className="grid grid-cols-3 gap-3">
              <div className="bg-emerald-50 rounded-xl p-3 text-center border border-emerald-200">
                <p className="text-2xl font-black text-emerald-700">{fmt(profileTotalSales)}</p>
                <p className="text-xs text-gray-500">{profileSales.length} ventes</p>
              </div>
              <div className="bg-red-50 rounded-xl p-3 text-center border border-red-200">
                <p className="text-2xl font-black text-red-600">{fmt(profileTotalDebts)}</p>
                <p className="text-xs text-gray-500">{profileDebts.filter(d=>d.status!=='paid').length} dettes</p>
              </div>
              <div className="bg-blue-50 rounded-xl p-3 text-center border border-blue-200">
                <p className="text-2xl font-black text-blue-700">{fmt(profileCollected)}</p>
                <p className="text-xs text-gray-500">Encaissé</p>
              </div>
            </div>
            {/* Recent Sales */}
            <div>
              <h4 className="font-bold text-gray-700 mb-2">🛒 Dernières ventes</h4>
              {profileSales.length === 0 ? <p className="text-sm text-gray-400 text-center py-3">Aucune vente</p> :
              <div className="space-y-1.5 max-h-40 overflow-y-auto">
                {profileSales.sort((a,b)=>b.date.localeCompare(a.date)).slice(0,10).map(s => (
                  <div key={s.id} className="flex justify-between items-center bg-gray-50 rounded-lg p-2.5 text-sm">
                    <div>
                      <p className="font-medium text-gray-800">{s.customerName}</p>
                      <p className="text-xs text-gray-400">{new Date(s.date).toLocaleDateString('fr-FR')} · {s.products}</p>
                    </div>
                    <span className="font-bold text-emerald-600">{fmt(s.amount)}</span>
                  </div>
                ))}
              </div>}
            </div>
            {/* Debts */}
            <div>
              <h4 className="font-bold text-gray-700 mb-2">💰 Dettes en cours</h4>
              {profileDebts.filter(d=>d.status!=='paid').length === 0 ? <p className="text-sm text-gray-400 text-center py-3">Aucune dette en cours ✅</p> :
              <div className="space-y-1.5 max-h-40 overflow-y-auto">
                {profileDebts.filter(d=>d.status!=='paid').map(d => {
                  const isOverdue = new Date(d.dueDate) < new Date();
                  return (
                    <div key={d.id} className={`flex justify-between items-center rounded-lg p-2.5 text-sm ${isOverdue ? 'bg-red-50 border border-red-200' : 'bg-amber-50 border border-amber-200'}`}>
                      <div>
                        <p className="font-medium text-gray-800">{d.customerName} {isOverdue && <span className="text-red-500 text-xs font-bold">⚠️ EN RETARD</span>}</p>
                        <p className="text-xs text-gray-400">Éch: {new Date(d.dueDate).toLocaleDateString('fr-FR')}</p>
                      </div>
                      <span className={`font-bold ${isOverdue ? 'text-red-600' : 'text-amber-600'}`}>{fmt(d.amount - d.amountPaid)}</span>
                    </div>
                  );
                })}
              </div>}
            </div>
            {/* Payment Breakdown */}
            <div className="bg-gray-50 rounded-xl p-3 border border-gray-200">
              <h4 className="font-bold text-gray-700 mb-2 text-sm">📊 Répartition paiements</h4>
              <div className="grid grid-cols-3 gap-2 text-center text-sm">
                <div><span className="font-bold text-green-600">{profileSales.filter(s=>s.paymentMethod==='cash').length}</span><p className="text-xs text-gray-400">Espèces</p></div>
                <div><span className="font-bold text-amber-600">{profileSales.filter(s=>s.paymentMethod==='credit').length}</span><p className="text-xs text-gray-400">Crédit</p></div>
                <div><span className="font-bold text-blue-600">{profileSales.filter(s=>s.paymentMethod==='check').length}</span><p className="text-xs text-gray-400">Chèque</p></div>
              </div>
            </div>
          </div>
          <div className="mt-5 flex justify-end"><BtnCancel onClick={() => setModal('none')} /></div>
        </Modal>
      )}

      {/* --- Overdue Alerts Full Modal --- */}
      {modal === 'overdueAlerts' && (
        <Modal title="🔔 Toutes les dettes en retard" onClose={() => setModal('none')}>
          <div className="space-y-3">
            <div className="bg-red-50 rounded-xl p-4 border border-red-200 text-center">
              <p className="text-3xl font-black text-red-600">{fmt(totalOverdueAmount)}</p>
              <p className="text-sm text-red-500">{overdueDebts.length} dettes en retard</p>
            </div>
            {overdueDebts.map(d => {
              const daysLate = Math.floor((Date.now() - new Date(d.dueDate).getTime()) / 86400000);
              return (
                <div key={d.id} className="bg-white border-2 border-red-200 rounded-xl p-4">
                  <div className="flex justify-between items-start mb-2">
                    <div>
                      <p className="font-bold text-gray-800">{d.customerName}</p>
                      <p className="text-xs text-gray-500">{getSalesmanName(d.salesmanId)}</p>
                    </div>
                    <span className="bg-red-100 text-red-700 px-3 py-1 rounded-full text-xs font-bold">{daysLate}j retard</span>
                  </div>
                  <div className="grid grid-cols-3 gap-2 text-center text-sm mb-3">
                    <div className="bg-gray-50 rounded-lg p-2"><p className="text-xs text-gray-400">Total</p><p className="font-bold">{fmt(d.amount)}</p></div>
                    <div className="bg-emerald-50 rounded-lg p-2"><p className="text-xs text-gray-400">Payé</p><p className="font-bold text-emerald-600">{fmt(d.amountPaid)}</p></div>
                    <div className="bg-red-50 rounded-lg p-2"><p className="text-xs text-gray-400">Reste</p><p className="font-bold text-red-600">{fmt(d.amount - d.amountPaid)}</p></div>
                  </div>
                  <button onClick={() => { setModal('none'); setTimeout(() => openPayModal(d), 100); }} className="w-full bg-emerald-600 hover:bg-emerald-700 text-white py-2 rounded-lg text-sm font-bold transition">💰 Effectuer un paiement</button>
                </div>
              );
            })}
          </div>
          <div className="mt-4 flex justify-end"><BtnCancel onClick={() => setModal('none')} /></div>
        </Modal>
      )}

      {/* --- Product Add/Edit Modal --- */}
      {(modal === 'addProduct' || modal === 'editProduct') && (
        <Modal title={modal === 'addProduct' ? '📦 Ajouter un produit' : '✏️ Modifier le produit'} onClose={() => setModal('none')}>
          <div className="space-y-4">
            <Field label="Nom du produit *" value={productForm.name} onChange={v => setProductForm({ ...productForm, name: v })} placeholder="Ex: Huile de table 5L" />
            <Field label="Catégorie *" value={productForm.category} onChange={v => setProductForm({ ...productForm, category: v })} placeholder="Ex: Huiles, Farines, Boissons..." />
            <FieldNumber label="Prix unitaire (DA) *" value={productForm.price} onChange={v => setProductForm({ ...productForm, price: v })} />
            <Field label="Unité de mesure *" value={productForm.unit} onChange={v => setProductForm({ ...productForm, unit: v })} placeholder="Ex: bidon, sac, paquet, pack" />
            <div className="grid grid-cols-2 gap-3">
              <FieldNumber label="Stock actuel" value={productForm.stock} onChange={v => setProductForm({ ...productForm, stock: v })} />
              <FieldNumber label="Stock minimum (alerte)" value={productForm.minStock} onChange={v => setProductForm({ ...productForm, minStock: v })} />
            </div>
            {productForm.stock > 0 && productForm.price > 0 && (
              <div className="bg-blue-50 rounded-xl p-3 border border-blue-200 text-center">
                <p className="text-xs text-blue-600">Valeur en stock</p>
                <p className="text-lg font-black text-blue-700">{fmt(productForm.stock * productForm.price)}</p>
              </div>
            )}
          </div>
          <div className="mt-6 flex justify-end gap-3">
            <BtnCancel onClick={() => setModal('none')} />
            <BtnSubmit label={modal === 'addProduct' ? 'Ajouter' : 'Enregistrer'} onClick={modal === 'addProduct' ? handleAddProduct : handleEditProduct} color="blue" />
          </div>
        </Modal>
      )}

      {/* --- Target Add/Edit Modal --- */}
      {(modal === 'addTarget' || modal === 'editTarget') && (
        <Modal title={modal === 'addTarget' ? '🎯 Définir un objectif' : '✏️ Modifier l\'objectif'} onClose={() => setModal('none')}>
          <div className="space-y-4">
            <div>
              <label className="block text-sm font-medium text-gray-700 mb-1">👤 Vendeur *</label>
              <select value={targetForm.salesmanId} onChange={e => setTargetForm({ ...targetForm, salesmanId: e.target.value })} className="w-full border border-gray-300 rounded-lg px-3 py-2.5 text-sm focus:ring-2 focus:ring-blue-500 focus:border-blue-500">
                <option value="">— Sélectionner un vendeur —</option>
                {salesmen.map(s => <option key={s.id} value={s.id}>{s.name}</option>)}
              </select>
            </div>
            <div className="grid grid-cols-2 gap-3">
              <div>
                <label className="block text-sm font-medium text-gray-700 mb-1">🗓️ Mois</label>
                <select value={targetForm.month} onChange={e => setTargetForm({ ...targetForm, month: parseInt(e.target.value) })} className="w-full border border-gray-300 rounded-lg px-3 py-2.5 text-sm">
                  {MONTHS.map((m, i) => <option key={i} value={i}>{m}</option>)}
                </select>
              </div>
              <div>
                <label className="block text-sm font-medium text-gray-700 mb-1">📆 Année</label>
                <select value={targetForm.year} onChange={e => setTargetForm({ ...targetForm, year: parseInt(e.target.value) })} className="w-full border border-gray-300 rounded-lg px-3 py-2.5 text-sm">
                  {availableYears.map(y => <option key={y} value={parseInt(y)}>{y}</option>)}
                </select>
              </div>
            </div>
            <FieldNumber label="🎯 Objectif de vente (DA) *" value={targetForm.targetAmount} onChange={v => setTargetForm({ ...targetForm, targetAmount: v })} />
            {targetForm.salesmanId && targetForm.targetAmount > 0 && (
              <div className="bg-indigo-50 rounded-xl p-4 border border-indigo-200">
                <p className="text-sm text-indigo-700 text-center">
                  <strong>{getSalesmanName(targetForm.salesmanId)}</strong> devra atteindre <strong>{fmt(targetForm.targetAmount)}</strong> en {MONTHS[targetForm.month]} {targetForm.year}
                </p>
                <p className="text-xs text-indigo-500 text-center mt-1">Soit ~{fmt(Math.round(targetForm.targetAmount / 30))} par jour · ~{fmt(Math.round(targetForm.targetAmount / 4))} par semaine</p>
              </div>
            )}
          </div>
          <div className="mt-6 flex justify-end gap-3">
            <BtnCancel onClick={() => setModal('none')} />
            <BtnSubmit label={modal === 'addTarget' ? 'Définir' : 'Enregistrer'} onClick={modal === 'addTarget' ? handleAddTarget : handleEditTarget} color="blue" />
          </div>
        </Modal>
      )}

      {/* --- Delete Confirmation Modals --- */}
      {modal === 'deleteSalesman' && (
        <Modal title="Confirmer la suppression" onClose={() => setModal('none')} small>
          <div className="text-center py-4">
            <IconWarning />
            <p className="mt-3 text-gray-700">Êtes-vous sûr de vouloir supprimer ce vendeur ?</p>
            <p className="text-sm text-red-500 mt-1">Toutes ses ventes et dettes associées seront aussi supprimées.</p>
          </div>
          <div className="mt-4 flex justify-center gap-3">
            <BtnCancel onClick={() => setModal('none')} />
            <BtnSubmit label="Supprimer" onClick={handleDeleteSalesman} color="red" />
          </div>
        </Modal>
      )}
      {modal === 'deleteSale' && (
        <Modal title="Confirmer la suppression" onClose={() => setModal('none')} small>
          <div className="text-center py-4">
            <IconWarning />
            <p className="mt-3 text-gray-700">Êtes-vous sûr de vouloir supprimer cette vente ?</p>
          </div>
          <div className="mt-4 flex justify-center gap-3">
            <BtnCancel onClick={() => setModal('none')} />
            <BtnSubmit label="Supprimer" onClick={handleDeleteSale} color="red" />
          </div>
        </Modal>
      )}
      {modal === 'deleteDebt' && (
        <Modal title="Confirmer la suppression" onClose={() => setModal('none')} small>
          <div className="text-center py-4">
            <IconWarning />
            <p className="mt-3 text-gray-700">Êtes-vous sûr de vouloir supprimer cette dette ?</p>
            <p className="text-sm text-red-500 mt-1">Tous les paiements associés seront aussi supprimés.</p>
          </div>
          <div className="mt-4 flex justify-center gap-3">
            <BtnCancel onClick={() => setModal('none')} />
            <BtnSubmit label="Supprimer" onClick={handleDeleteDebt} color="red" />
          </div>
        </Modal>
      )}
      {modal === 'deleteProduct' && (
        <Modal title="Confirmer la suppression" onClose={() => setModal('none')} small>
          <div className="text-center py-4">
            <IconWarning />
            <p className="mt-3 text-gray-700">Êtes-vous sûr de vouloir supprimer ce produit ?</p>
          </div>
          <div className="mt-4 flex justify-center gap-3">
            <BtnCancel onClick={() => setModal('none')} />
            <BtnSubmit label="Supprimer" onClick={handleDeleteProduct} color="red" />
          </div>
        </Modal>
      )}
      {modal === 'deleteTarget' && (
        <Modal title="Confirmer la suppression" onClose={() => setModal('none')} small>
          <div className="text-center py-4">
            <IconWarning />
            <p className="mt-3 text-gray-700">Êtes-vous sûr de vouloir supprimer cet objectif ?</p>
          </div>
          <div className="mt-4 flex justify-center gap-3">
            <BtnCancel onClick={() => setModal('none')} />
            <BtnSubmit label="Supprimer" onClick={handleDeleteTarget} color="red" />
          </div>
        </Modal>
      )}
    </div>
  );
}

// ==================== SUB COMPONENTS ====================

function StatCard({ color, label, value, icon, sub }: { color: string; label: string; value: string; icon: React.ReactNode; sub?: string }) {
  const colors: Record<string, string> = {
    emerald: 'from-emerald-500 to-emerald-700 shadow-emerald-200',
    blue: 'from-blue-500 to-blue-700 shadow-blue-200',
    amber: 'from-amber-500 to-amber-700 shadow-amber-200',
    teal: 'from-teal-500 to-teal-700 shadow-teal-200',
  };
  return (
    <div className={`bg-gradient-to-br ${colors[color]} rounded-xl p-5 text-white shadow-lg`}>
      <div className="flex items-center justify-between">
        <div>
          <p className="text-sm text-white/80">{label}</p>
          <p className="text-2xl font-bold mt-1">{value}</p>
          {sub && <p className="text-xs text-white/60 mt-0.5">{sub}</p>}
        </div>
        <div className="bg-white/20 rounded-lg p-2.5">{icon}</div>
      </div>
    </div>
  );
}

function Modal({ title, children, onClose, small }: { title: string; children: React.ReactNode; onClose: () => void; small?: boolean }) {
  return (
    <div className="fixed inset-0 z-50 flex items-center justify-center p-4">
      <div className="fixed inset-0 bg-black/50 backdrop-blur-sm" onClick={onClose} />
      <div className={`relative bg-white rounded-2xl shadow-2xl w-full ${small ? 'max-w-md' : 'max-w-lg'} max-h-[90vh] overflow-y-auto`}>
        <div className="sticky top-0 bg-white border-b border-gray-100 px-6 py-4 rounded-t-2xl flex items-center justify-between z-10">
          <h3 className="text-lg font-bold text-gray-800">{title}</h3>
          <button onClick={onClose} className="p-1.5 text-gray-400 hover:text-gray-600 hover:bg-gray-100 rounded-lg transition"><IconX /></button>
        </div>
        <div className="px-6 py-5">{children}</div>
      </div>
    </div>
  );
}

function Field({ label, value, onChange, placeholder, type = 'text' }: { label: string; value: string; onChange: (v: string) => void; placeholder?: string; type?: string }) {
  return (
    <div>
      <label className="block text-sm font-medium text-gray-700 mb-1">{label}</label>
      <input type={type} value={value} onChange={e => onChange(e.target.value)} placeholder={placeholder} className="w-full border border-gray-300 rounded-lg px-3 py-2.5 text-sm focus:ring-2 focus:ring-blue-500 focus:border-blue-500 transition" />
    </div>
  );
}

function FieldNumber({ label, value, onChange }: { label: string; value: number; onChange: (v: number) => void }) {
  return (
    <div>
      <label className="block text-sm font-medium text-gray-700 mb-1">{label}</label>
      <input type="number" min={0} value={value || ''} onChange={e => onChange(parseFloat(e.target.value) || 0)} className="w-full border border-gray-300 rounded-lg px-3 py-2.5 text-sm focus:ring-2 focus:ring-blue-500 focus:border-blue-500 transition" />
    </div>
  );
}

function BtnCancel({ onClick }: { onClick: () => void }) {
  return <button onClick={onClick} className="px-5 py-2.5 border border-gray-300 text-gray-700 rounded-lg text-sm font-medium hover:bg-gray-50 transition">Annuler</button>;
}

function BtnSubmit({ label, onClick, color }: { label: string; onClick: () => void; color: string }) {
  const colors: Record<string, string> = {
    blue: 'bg-blue-600 hover:bg-blue-700 focus:ring-blue-500',
    emerald: 'bg-emerald-600 hover:bg-emerald-700 focus:ring-emerald-500',
    amber: 'bg-amber-600 hover:bg-amber-700 focus:ring-amber-500',
    red: 'bg-red-600 hover:bg-red-700 focus:ring-red-500',
  };
  return <button onClick={onClick} className={`px-5 py-2.5 ${colors[color]} text-white rounded-lg text-sm font-medium shadow transition focus:ring-2 focus:ring-offset-2`}>{label}</button>;
}
