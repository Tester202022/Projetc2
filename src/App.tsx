import React, { useState, useEffect, useCallback, useRef, useMemo } from 'react';
import { 
  LayoutDashboard, 
  Package, 
  ShoppingCart, 
  DollarSign, 
  AlertTriangle,
  Plus,
  CheckCircle2,
  Clock,
  ChevronRight,
  Menu,
  X,
  FileUp,
  Loader2,
  Search,
  Filter,
  Paperclip,
  AlertCircle,
  Edit,
  ChevronDown,
  FileDown,
  Trash2,
  Minus,
  Users,
  Eye,
  Printer,
  FileText,
  Camera,
  Check,
  Truck,
  Copy
} from 'lucide-react';
import { motion, AnimatePresence } from 'motion/react';
import * as XLSX from 'xlsx';
import { QRCodeCanvas } from 'qrcode.react';
import { Html5QrcodeScanner } from 'html5-qrcode';
import * as pdfjsLib from 'pdfjs-dist';
// @ts-ignore
import pdfjsWorker from 'pdfjs-dist/build/pdf.worker.mjs?url';
import { jsPDF } from 'jspdf';
import autoTable from 'jspdf-autotable';

// Configuração do Worker do PDF.js usando o bundle local do Vite
pdfjsLib.GlobalWorkerOptions.workerSrc = pdfjsWorker;

import { auth, db } from './firebase';
import { onAuthStateChanged, signInWithPopup, GoogleAuthProvider, signOut, User } from 'firebase/auth';
import { 
  collection, 
  onSnapshot, 
  doc, 
  addDoc, 
  setDoc, 
  updateDoc, 
  deleteDoc, 
  query, 
  where, 
  orderBy, 
  getDocs,
  getDoc,
  serverTimestamp,
  Transaction,
  runTransaction
} from 'firebase/firestore';

// --- Types ---
interface Client {
  id: string;
  name: string;
  fantasyName?: string;
  cnpj: string;
  address: string;
  cep?: string;
  city?: string;
  phone: string;
  email?: string;
}

interface Product {
  id: string; // Código do produto
  name: string;
  type: 'Sacola' | 'Saco' | 'Envelope' | 'Bobina';
  width: number;
  height: number;
  micra: number;
  color: string;
  weightPerThousand: number; // kg/milheiro
  extrusion: string; // Valor da extrusão
  cutting: string;   // Valor do corte
  materialMix: { materialId: string; percentage: number }[];
}

interface OrderItem {
  productId: string;
  productName: string;
  quantity: number;
  unitPrice: number;
  calculatedWeight: number;
}

interface Order {
  id: string;
  clientId: string;
  clientName: string;
  items: OrderItem[];
  totalValue: number;
  totalWeight: number;
  status: 'Pendente' | 'Em Produção' | 'Pronto' | 'Expedição' | 'Entregue';
  date: string;
}

interface StockItem {
  id: string;
  name: string;
  quantity: number;
  minQuantity: number;
  supplier: string;
  category: string;
  unit: string;
}

interface Label {
  id: string;
  materialId: string;
  materialName: string;
  weight: number;
  unit: string;
  supplier: string;
  batchNumber: string;
  status: 'Disponível' | 'Consumido';
  createdAt: string;
  consumedAt?: string;
}

interface FinanceItem {
  id: string;
  orderNumber?: string;
  invoiceNumber?: string;
  description: string;
  value: number;
  dueDate: string;
  status: 'Pago' | 'Pendente';
  type: 'Receber' | 'Pagar';
  category?: string;
  proofName?: string;
}

interface DashboardData {
  monthlySales: number;
  openOrdersCount: number;
  criticalStockCount: number;
  criticalStock: StockItem[];
  overdueBills: FinanceItem[];
}

interface ProductionOP {
  id: string;
  orderId: string;
  client: string;
  productId: string;
  productName: string;
  productType: string;
  quantity: number;
  finishedQuantity?: number;
  targetWeight: number;
  extrusion?: string;
  cutting?: string;
  materialMix?: { materialId: string; percentage: number }[];
  status: 'Extrusão' | 'Impressão' | 'Corte/Solda' | 'Expedição' | 'Finalizado' | 'Entregue' | string;
  photoUrl?: string;
  history: any[];
  createdAt: string;
  finishedAt?: string;
}

// --- Components ---

const Scanner = ({ onScanSuccess }: { onScanSuccess: (text: string) => void }) => {
  useEffect(() => {
    const scanner = new Html5QrcodeScanner(
      "reader",
      { fps: 10, qrbox: { width: 250, height: 250 } },
      /* verbose= */ false
    );
    scanner.render(onScanSuccess, (error) => {
      // console.warn(error);
    });

    return () => {
      scanner.clear().catch(error => console.error("Failed to clear scanner", error));
    };
  }, [onScanSuccess]);

  return <div id="reader" className="w-full"></div>;
};

const Dashboard = ({ data }: { data: DashboardData }) => {
  if (!data) return <div className="p-8">Carregando...</div>;

  return (
    <div className="space-y-6">
      <header>
        <h1 className="text-3xl font-bold text-slate-900">Dashboard SouPlastic</h1>
        <p className="text-slate-500">Visão geral da sua fábrica em tempo real.</p>
      </header>

      <div className="grid grid-cols-1 md:grid-cols-3 gap-6">
        <motion.div 
          initial={{ opacity: 0, y: 20 }}
          animate={{ opacity: 1, y: 0 }}
          className="bg-white p-6 rounded-2xl shadow-sm border border-slate-100"
        >
          <div className="flex items-center justify-between mb-4">
            <div className="p-2 bg-blue-50 rounded-lg">
              <Package className="text-blue-600" size={24} />
            </div>
            <span className="text-xs font-semibold text-blue-600 bg-blue-50 px-2 py-1 rounded-full">Ativos</span>
          </div>
          <h3 className="text-slate-500 text-sm font-medium">Pedidos em Aberto</h3>
          <p className="text-2xl font-bold text-slate-900">{data.openOrdersCount} Pedidos</p>
        </motion.div>

        <motion.div 
          initial={{ opacity: 0, y: 20 }}
          animate={{ opacity: 1, y: 0 }}
          transition={{ delay: 0.1 }}
          className="bg-white p-6 rounded-2xl shadow-sm border border-slate-100"
        >
          <div className="flex items-center justify-between mb-4">
            <div className="p-2 bg-orange-50 rounded-lg">
              <AlertTriangle className="text-orange-600" size={24} />
            </div>
            {data.criticalStockCount > 0 && (
              <span className="text-xs font-semibold text-orange-600 bg-orange-50 px-2 py-1 rounded-full">Ação Necessária</span>
            )}
          </div>
          <h3 className="text-slate-500 text-sm font-medium">Estoque Crítico</h3>
          <p className="text-2xl font-bold text-slate-900">{data.criticalStockCount} Materiais</p>
        </motion.div>

        <motion.div 
          initial={{ opacity: 0, y: 20 }}
          animate={{ opacity: 1, y: 0 }}
          transition={{ delay: 0.2 }}
          className="bg-white p-6 rounded-2xl shadow-sm border border-slate-100"
        >
          <div className="flex items-center justify-between mb-4">
            <div className="p-2 bg-red-50 rounded-lg">
              <Clock className="text-red-600" size={24} />
            </div>
            {data.overdueBills.length > 0 && (
              <span className="text-xs font-semibold text-red-600 bg-red-50 px-2 py-1 rounded-full">Vencidos</span>
            )}
          </div>
          <h3 className="text-slate-500 text-sm font-medium">Contas em Atraso</h3>
          <p className="text-2xl font-bold text-slate-900">{data.overdueBills.length} Boletos</p>
        </motion.div>
      </div>

      <div className="grid grid-cols-1 lg:grid-cols-2 gap-6">
        <div className="bg-white p-6 rounded-2xl shadow-sm border border-slate-100">
          <h3 className="text-lg font-bold text-slate-900 mb-4">Alertas de Compra Urgente</h3>
          <div className="space-y-4">
            {(data.criticalStock || []).length === 0 ? (
              <p className="text-slate-400 text-sm italic">Nenhum alerta no momento.</p>
            ) : (
              (data.criticalStock || []).map(item => (
                <div key={`crit-${item.id}`} className="flex items-center justify-between p-3 bg-slate-50 rounded-xl">
                  <div>
                    <p className="font-semibold text-slate-800">{item.name}</p>
                    <p className="text-xs text-slate-500">Fornecedor: {item.supplier}</p>
                  </div>
                  <div className="text-right">
                    <p className="text-sm font-bold text-red-600">{item.quantity}kg</p>
                    <p className="text-[10px] uppercase tracking-wider font-bold text-slate-400">Mín: {item.minQuantity}kg</p>
                  </div>
                </div>
              ))
            )}
          </div>
        </div>

        <div className="bg-white p-6 rounded-2xl shadow-sm border border-slate-100">
          <h3 className="text-lg font-bold text-slate-900 mb-4 flex items-center gap-2">
            <AlertCircle className="text-red-600" size={20} /> Cobrança Prioritária (Atrasados)
          </h3>
          <div className="space-y-4">
            {(data.overdueBills || []).length === 0 ? (
              <p className="text-slate-400 text-sm italic">Tudo em dia! Nenhum boleto atrasado.</p>
            ) : (
              (data.overdueBills || []).map(bill => (
                <div key={`bill-${bill.id}`} className="flex items-center justify-between p-3 border-l-4 border-red-600 bg-red-50 rounded-r-xl">
                  <div>
                    <p className="font-semibold text-slate-800">{bill.description}</p>
                    <p className="text-xs text-red-500 font-bold">VENCIDO EM {new Date(bill.dueDate).toLocaleDateString('pt-BR')}</p>
                  </div>
                  <div className="text-right">
                    <p className="font-bold text-red-700">R$ {bill.value.toLocaleString('pt-BR')}</p>
                    <span className="text-[10px] px-1.5 py-0.5 bg-red-600 text-white rounded font-bold uppercase animate-pulse">Atrasado</span>
                  </div>
                </div>
              ))
            )}
          </div>
        </div>
      </div>
    </div>
  );
};

const Stock = ({ 
  stock, 
  labels, 
  onAddItem, 
  onUpdateItem, 
  onDeleteItem 
}: { 
  stock: StockItem[], 
  labels: Label[],
  onAddItem: (data: any) => void,
  onUpdateItem: (id: string, data: any, collection?: string) => void,
  onDeleteItem: (id: string) => void
}) => {
  const [showAdd, setShowAdd] = useState(false);
  const [showBulkEntry, setShowBulkEntry] = useState(false);
  const [showScanner, setShowScanner] = useState(false);
  const [generatedLabels, setGeneratedLabels] = useState<Label[]>([]);
  const [searchTerm, setSearchTerm] = useState('');
  const [selectedCategory, setSelectedCategory] = useState('Todos');
  const [editingItem, setEditingItem] = useState<StockItem | null>(null);
  const [itemToDeleteStock, setItemToDeleteStock] = useState<StockItem | null>(null);
  const [newItem, setNewItem] = useState({ 
    name: '', 
    quantity: 0, 
    minQuantity: 100, 
    supplier: '',
    category: 'Matéria Prima',
    unit: 'kg'
  });

  const [bulkEntry, setBulkEntry] = useState({
    materialId: '',
    totalQuantity: 0,
    bagWeight: 25,
    supplier: '',
    batchNumber: ''
  });

  const categories = [
    'Matéria Prima', 
    'Pigmento', 
    'Tintas', 
    'Solvente', 
    'Retardador', 
    'Sacolas', 
    'Bobinas', 
    'Saco de Lixo', 
    'Outros'
  ];

  const units = ['kg', 'L', 'un', 'milheiro', 'bobina'];

  const handleAdd = async (e: React.FormEvent) => {
    e.preventDefault();
    await onAddStock(newItem); // Defined below or passed from App
    setShowAdd(false);
    setNewItem({ 
      name: '', 
      quantity: 0, 
      minQuantity: 100, 
      supplier: '',
      category: 'Matéria Prima',
      unit: 'kg'
    });
  };

  const onAddStock = async (itemData: any) => {
    const id = Date.now().toString();
    await setDoc(doc(db, 'stock', id), { ...itemData, id: id });
  };

  const handleBulkEntrySubmit = async (e: React.FormEvent) => {
    e.preventDefault();
    const material = stock.find(s => s.id === bulkEntry.materialId);
    if (!material) return;

    const numBags = Math.floor(bulkEntry.totalQuantity / bulkEntry.bagWeight);
    const timestamp = Date.now();
    const newLabels: Label[] = [];

    for (let i = 1; i <= numBags; i++) {
      const labelId = `LBL-${timestamp}-${i}`;
      const labelData: Label = {
        id: labelId,
        materialId: bulkEntry.materialId,
        materialName: material.name,
        weight: bulkEntry.bagWeight,
        unit: material.unit,
        supplier: bulkEntry.supplier,
        batchNumber: bulkEntry.batchNumber,
        status: 'Disponível',
        createdAt: new Date().toISOString()
      };
      newLabels.push(labelData);
      await setDoc(doc(db, 'labels', labelId), labelData);
    }

    await onUpdateItem(bulkEntry.materialId, { quantity: material.quantity + Number(bulkEntry.totalQuantity) });
    
    setGeneratedLabels(newLabels);
    setShowBulkEntry(false);
  };

  const handleScanSuccess = useCallback(async (decodedText: string) => {
    if (!decodedText.startsWith('LBL-')) return;
    
    const label = labels.find(l => l.id === decodedText);
    if (!label) {
      alert("Etiqueta não encontrada.");
      return;
    }
    if (label.status === 'Consumido') {
      alert("Etiqueta já consumida.");
      return;
    }

    const material = stock.find(s => s.id === label.materialId);
    if (material) {
      await onUpdateItem(material.id.toString(), { quantity: material.quantity - label.weight });
      await onUpdateItem(label.id, { status: 'Consumido', consumedAt: new Date().toISOString() }, 'labels');
      alert('Baixa realizada com sucesso!');
      setShowScanner(false);
    }
  }, [labels, stock, onUpdateItem]);

  const handleEdit = async (e: React.FormEvent) => {
    e.preventDefault();
    if (!editingItem) return;
    await onUpdateItem(editingItem.id.toString(), editingItem);
    setEditingItem(null);
  };

  const handleDeleteStock = async () => {
    if (!itemToDeleteStock) return;
    await onDeleteItem(itemToDeleteStock.id.toString());
    setItemToDeleteStock(null);
  };

  const adjustQuantity = async (id: string, amount: number) => {
    const item = stock.find(s => s.id === id);
    if (!item) return;
    const newQty = Math.max(0, item.quantity + amount);
    await onUpdateItem(id, { quantity: newQty });
  };

  const filteredStock = stock.filter(item => {
    const matchesSearch = item.name.toLowerCase().includes(searchTerm.toLowerCase()) || 
                         item.supplier.toLowerCase().includes(searchTerm.toLowerCase());
    const matchesCategory = selectedCategory === 'Todos' || item.category === selectedCategory;
    return matchesSearch && matchesCategory;
  });

  return (
    <div className="space-y-6">
      <div className="flex flex-col md:flex-row justify-between items-start md:items-center gap-4">
        <div>
          <h2 className="text-2xl font-bold text-slate-900">Gestão de Estoque</h2>
          <p className="text-slate-500 text-sm">Controle de insumos, materiais e produtos acabados.</p>
        </div>
        <div className="flex gap-2">
          <button 
            onClick={() => setShowScanner(true)}
            className="bg-emerald-600 hover:bg-emerald-700 text-white px-4 py-2 rounded-xl flex items-center gap-2 transition-colors shadow-lg shadow-emerald-200"
          >
            <Search size={20} /> Ler QR Code
          </button>
          <button 
            onClick={() => setShowBulkEntry(true)}
            className="bg-indigo-600 hover:bg-indigo-700 text-white px-4 py-2 rounded-xl flex items-center gap-2 transition-colors shadow-lg shadow-indigo-200"
          >
            <FileUp size={20} /> Entrada por Lote
          </button>
          <button 
            onClick={() => setShowAdd(true)}
            className="bg-blue-600 hover:bg-blue-700 text-white px-4 py-2 rounded-xl flex items-center gap-2 transition-colors shadow-lg shadow-blue-200"
          >
            <Plus size={20} /> Novo Material
          </button>
        </div>
      </div>

      {/* Filtros e Categorias */}
      <div className="grid grid-cols-1 lg:grid-cols-4 gap-6">
        <div className="lg:col-span-1 space-y-4">
          <div className="bg-white p-4 rounded-2xl border border-slate-100 shadow-sm">
            <h3 className="text-xs font-bold text-slate-400 uppercase mb-4 tracking-wider">Categorias</h3>
            <div className="flex flex-col gap-1">
              <button 
                onClick={() => setSelectedCategory('Todos')}
                className={`text-left px-3 py-2 rounded-lg text-sm font-medium transition-colors ${selectedCategory === 'Todos' ? 'bg-blue-50 text-blue-600' : 'text-slate-600 hover:bg-slate-50'}`}
              >
                Todos os Itens
              </button>
              {categories.map(cat => (
                <button 
                  key={`filter-${cat}`}
                  onClick={() => setSelectedCategory(cat)}
                  className={`text-left px-3 py-2 rounded-lg text-sm font-medium transition-colors ${selectedCategory === cat ? 'bg-blue-50 text-blue-600' : 'text-slate-600 hover:bg-slate-50'}`}
                >
                  {cat}
                </button>
              ))}
            </div>
          </div>

          <div className="bg-blue-600 p-6 rounded-2xl text-white shadow-lg shadow-blue-100">
            <AlertTriangle className="mb-3 opacity-80" size={24} />
            <h4 className="font-bold mb-1">Alerta de Estoque</h4>
            <p className="text-blue-100 text-xs leading-relaxed">
              {stock.filter(i => i.quantity < i.minQuantity).length} itens estão abaixo do nível mínimo de segurança.
            </p>
          </div>
        </div>

        <div className="lg:col-span-3 space-y-4">
          <div className="bg-white p-4 rounded-2xl border border-slate-100 shadow-sm flex gap-4">
            <div className="flex-1 relative">
              <Search className="absolute left-3 top-1/2 -translate-y-1/2 text-slate-400" size={18} />
              <input 
                type="text"
                placeholder="Pesquisar material ou fornecedor..."
                className="w-full pl-10 pr-4 py-2 bg-slate-50 border border-slate-200 rounded-xl outline-none focus:ring-2 focus:ring-blue-500"
                value={searchTerm}
                onChange={e => setSearchTerm(e.target.value)}
              />
            </div>
          </div>

          <div className="bg-white rounded-2xl shadow-sm border border-slate-100 overflow-hidden">
            <div className="overflow-x-auto">
              <table className="w-full text-left border-collapse">
                <thead>
                  <tr className="bg-slate-50 border-b border-slate-100">
                    <th className="p-4 text-xs font-bold text-slate-400 uppercase tracking-wider">Material</th>
                    <th className="p-4 text-xs font-bold text-slate-400 uppercase tracking-wider">Categoria</th>
                    <th className="p-4 text-xs font-bold text-slate-400 uppercase tracking-wider">Quantidade</th>
                    <th className="p-4 text-xs font-bold text-slate-400 uppercase tracking-wider">Mínimo</th>
                    <th className="p-4 text-xs font-bold text-slate-400 uppercase tracking-wider">Status</th>
                    <th className="p-4 text-xs font-bold text-slate-400 uppercase tracking-wider text-center">Ações</th>
                  </tr>
                </thead>
                <tbody className="divide-y divide-slate-50">
                  {filteredStock.length === 0 ? (
                    <tr>
                      <td colSpan={6} className="p-12 text-center text-slate-500">
                        Nenhum item encontrado nesta categoria.
                      </td>
                    </tr>
                  ) : (
                    filteredStock.map(item => (
                      <tr key={item.id} className="hover:bg-slate-50/50 transition-colors">
                        <td className="p-4">
                          <p className="font-bold text-slate-800">{item.name}</p>
                          <p className="text-[10px] text-slate-400 uppercase font-bold">{item.supplier}</p>
                        </td>
                        <td className="p-4">
                          <span className="text-xs font-medium text-slate-500 bg-slate-100 px-2 py-1 rounded-lg">
                            {item.category}
                          </span>
                        </td>
                        <td className="p-4">
                          <div className="flex items-center gap-2">
                            <button 
                              onClick={() => adjustQuantity(item.id, -1)}
                              className="p-1 bg-slate-100 hover:bg-red-100 hover:text-red-600 rounded transition-colors"
                            >
                              <Minus size={12} />
                            </button>
                            <span className="font-mono font-bold text-slate-700 min-w-[40px] text-center">{item.quantity}</span>
                            <button 
                              onClick={() => adjustQuantity(item.id, 1)}
                              className="p-1 bg-slate-100 hover:bg-emerald-100 hover:text-emerald-600 rounded transition-colors"
                            >
                              <Plus size={12} />
                            </button>
                            <span className="text-[10px] text-slate-400 uppercase">{item.unit || 'kg'}</span>
                          </div>
                        </td>
                        <td className="p-4 text-slate-500 font-mono text-sm">{item.minQuantity}</td>
                        <td className="p-4">
                          {item.quantity < item.minQuantity ? (
                            <span className="inline-flex items-center gap-1 text-[10px] font-black text-red-600 bg-red-50 px-2 py-1 rounded uppercase border border-red-100 animate-pulse">
                              <AlertTriangle size={10} /> Reposição
                            </span>
                          ) : (
                            <span className="inline-flex items-center gap-1 text-[10px] font-black text-emerald-600 bg-emerald-50 px-2 py-1 rounded uppercase border border-emerald-100">
                              <CheckCircle2 size={10} /> Normal
                            </span>
                          )}
                        </td>
                        <td className="p-4">
                          <div className="flex items-center justify-center gap-1">
                            <button 
                              onClick={() => setEditingItem(item)}
                              className="p-1.5 bg-blue-600 text-white rounded hover:opacity-80 transition-all"
                              title="Editar"
                            >
                              <Edit size={14} />
                            </button>
                            <button 
                              onClick={() => setItemToDeleteStock(item)}
                              className="p-1.5 bg-red-600 text-white rounded hover:opacity-80 transition-all"
                              title="Excluir"
                            >
                              <Trash2 size={14} />
                            </button>
                          </div>
                        </td>
                      </tr>
                    ))
                  )}
                </tbody>
              </table>
            </div>
          </div>
        </div>
      </div>

      <AnimatePresence>
        {showBulkEntry && (
          <div className="fixed inset-0 bg-black/50 backdrop-blur-sm flex items-center justify-center p-4 z-50">
            <motion.div 
              initial={{ scale: 0.9, opacity: 0 }}
              animate={{ scale: 1, opacity: 1 }}
              exit={{ scale: 0.9, opacity: 0 }}
              className="bg-white rounded-3xl p-8 w-[95%] max-w-lg shadow-2xl max-h-[90vh] overflow-y-auto"
            >
              <div className="flex justify-between items-center mb-6">
                <h3 className="text-2xl font-bold text-slate-900">Entrada por Lote</h3>
                <button onClick={() => setShowBulkEntry(false)} className="p-2 bg-slate-100 hover:bg-slate-200 rounded-full text-slate-600 transition-colors">
                  <X size={20} />
                </button>
              </div>
              <form onSubmit={handleBulkEntrySubmit} className="space-y-6">
                <div className="grid grid-cols-1 md:grid-cols-2 gap-4">
                  <div className="md:col-span-2">
                    <label className="block text-xs font-bold text-slate-400 uppercase mb-1 tracking-wider">Material</label>
                    <select 
                      required
                      className="w-full p-4 bg-slate-50 border border-slate-200 rounded-2xl focus:ring-2 focus:ring-blue-500 outline-none transition-all"
                      value={bulkEntry.materialId}
                      onChange={e => setBulkEntry({...bulkEntry, materialId: e.target.value})}
                    >
                      <option value="">Selecione o material...</option>
                      {stock.map(item => (
                        <option key={item.id} value={item.id}>{item.name} ({item.unit})</option>
                      ))}
                    </select>
                  </div>
                  
                  <div>
                    <label className="block text-xs font-bold text-slate-400 uppercase mb-1 tracking-wider">Quantidade Total</label>
                    <input 
                      type="number"
                      required
                      className="w-full p-4 bg-slate-50 border border-slate-200 rounded-2xl focus:ring-2 focus:ring-blue-500 outline-none transition-all font-mono"
                      value={bulkEntry.totalQuantity}
                      onChange={e => setBulkEntry({...bulkEntry, totalQuantity: Number(e.target.value)})}
                      placeholder="Ex: 1000"
                    />
                  </div>

                  <div>
                    <label className="block text-xs font-bold text-slate-400 uppercase mb-1 tracking-wider">Peso por Saco/Unid</label>
                    <input 
                      type="number"
                      required
                      className="w-full p-4 bg-slate-50 border border-slate-200 rounded-2xl focus:ring-2 focus:ring-blue-500 outline-none transition-all font-mono"
                      value={bulkEntry.bagWeight}
                      onChange={e => setBulkEntry({...bulkEntry, bagWeight: Number(e.target.value)})}
                      placeholder="Ex: 25"
                    />
                  </div>

                  <div className="md:col-span-2">
                    <label className="block text-xs font-bold text-slate-400 uppercase mb-1 tracking-wider">Fornecedor</label>
                    <input 
                      required
                      className="w-full p-4 bg-slate-50 border border-slate-200 rounded-2xl focus:ring-2 focus:ring-blue-500 outline-none transition-all"
                      value={bulkEntry.supplier}
                      onChange={e => setBulkEntry({...bulkEntry, supplier: e.target.value})}
                      placeholder="Nome do fornecedor"
                    />
                  </div>

                  <div className="md:col-span-2">
                    <label className="block text-xs font-bold text-slate-400 uppercase mb-1 tracking-wider">Número do Lote</label>
                    <input 
                      required
                      className="w-full p-4 bg-slate-50 border border-slate-200 rounded-2xl focus:ring-2 focus:ring-blue-500 outline-none transition-all"
                      value={bulkEntry.batchNumber}
                      onChange={e => setBulkEntry({...bulkEntry, batchNumber: e.target.value})}
                      placeholder="Ex: LOT-2024-001"
                    />
                  </div>
                </div>

                <div className="bg-blue-50 p-4 rounded-2xl border border-blue-100">
                  <p className="text-sm text-blue-700 font-medium">
                    Serão geradas <span className="font-bold">{bulkEntry.bagWeight > 0 ? Math.floor(bulkEntry.totalQuantity / bulkEntry.bagWeight) : 0}</span> etiquetas individuais.
                  </p>
                </div>

                <div className="flex gap-3 pt-4">
                  <button 
                    type="button"
                    onClick={() => setShowBulkEntry(false)}
                    className="flex-1 p-4 bg-slate-100 text-slate-600 rounded-2xl font-bold hover:bg-slate-200 transition-all"
                  >
                    Cancelar
                  </button>
                  <button 
                    type="submit" 
                    className="flex-[2] bg-indigo-600 text-white p-4 rounded-2xl font-bold hover:bg-indigo-700 transition-all shadow-lg shadow-indigo-100"
                  >
                    Gerar Etiquetas
                  </button>
                </div>
              </form>
            </motion.div>
          </div>
        )}
      </AnimatePresence>

      <AnimatePresence>
        {generatedLabels.length > 0 && (
          <div className="fixed inset-0 bg-black/50 backdrop-blur-sm flex items-center justify-center p-4 z-50">
            <motion.div 
              initial={{ scale: 0.9, opacity: 0 }}
              animate={{ scale: 1, opacity: 1 }}
              exit={{ scale: 0.9, opacity: 0 }}
              className="bg-white rounded-3xl p-8 w-[95%] max-w-4xl shadow-2xl max-h-[90vh] overflow-y-auto"
            >
              <div className="flex justify-between items-center mb-6 sticky top-0 bg-white pb-4 z-10">
                <div>
                  <h3 className="text-2xl font-bold text-slate-900">Etiquetas Geradas</h3>
                  <p className="text-slate-500 text-sm">Imprima estas etiquetas e cole nos sacos/unidades.</p>
                </div>
                <div className="flex gap-2">
                  <button 
                    onClick={() => window.print()}
                    className="p-3 bg-blue-600 text-white rounded-xl font-bold hover:bg-blue-700 transition-all flex items-center gap-2"
                  >
                    <FileDown size={20} /> Imprimir Tudo
                  </button>
                  <button onClick={() => setGeneratedLabels([])} className="p-2 bg-slate-100 hover:bg-slate-200 rounded-full text-slate-600 transition-colors">
                    <X size={20} />
                  </button>
                </div>
              </div>
              
              <div className="grid grid-cols-1 sm:grid-cols-2 md:grid-cols-3 gap-4 print:block">
                {generatedLabels.map((label) => (
                  <div key={label.id} className="p-4 border-2 border-slate-200 rounded-2xl flex flex-col items-center text-center space-y-2 print:border-black print:mb-8 print:break-inside-avoid">
                    <div className="bg-white p-2 border border-slate-100 rounded-lg">
                      <QRCodeCanvas value={label.id} size={120} />
                    </div>
                    <p className="text-xs font-black text-slate-400 uppercase tracking-widest">{label.id}</p>
                    <h4 className="font-bold text-slate-900 leading-tight">{label.materialName}</h4>
                    <div className="flex gap-2 text-sm font-bold text-slate-600">
                      <span>{label.weight}{label.unit}</span>
                      <span className="text-slate-300">|</span>
                      <span>Lote: {label.batchNumber}</span>
                    </div>
                    <p className="text-[10px] text-slate-400 uppercase font-medium">{label.supplier}</p>
                  </div>
                ))}
              </div>
            </motion.div>
          </div>
        )}
      </AnimatePresence>

      <AnimatePresence>
        {showScanner && (
          <div className="fixed inset-0 bg-black/50 backdrop-blur-sm flex items-center justify-center p-4 z-50">
            <motion.div 
              initial={{ scale: 0.9, opacity: 0 }}
              animate={{ scale: 1, opacity: 1 }}
              exit={{ scale: 0.9, opacity: 0 }}
              className="bg-white rounded-3xl p-8 w-[95%] max-w-md shadow-2xl max-h-[90vh] overflow-y-auto"
            >
              <div className="flex justify-between items-center mb-6">
                <h3 className="text-2xl font-bold text-slate-900">Escanear Etiqueta</h3>
                <button onClick={() => setShowScanner(false)} className="p-2 bg-slate-100 hover:bg-slate-200 rounded-full text-slate-600 transition-colors">
                  <X size={20} />
                </button>
              </div>
              <div className="space-y-6">
                <div className="overflow-hidden rounded-2xl border-4 border-emerald-500 shadow-lg shadow-emerald-100">
                  <Scanner onScanSuccess={handleScanSuccess} />
                </div>
                <div className="bg-emerald-50 p-4 rounded-2xl border border-emerald-100 text-center">
                  <p className="text-sm text-emerald-700 font-medium">
                    Aponte a câmera para o QR Code da etiqueta para dar baixa automática no estoque.
                  </p>
                </div>
                <button 
                  onClick={() => setShowScanner(false)}
                  className="w-full p-4 bg-slate-100 text-slate-600 rounded-2xl font-bold hover:bg-slate-200 transition-all"
                >
                  Cancelar
                </button>
              </div>
            </motion.div>
          </div>
        )}
      </AnimatePresence>

      <AnimatePresence>
        {editingItem && (
          <div className="fixed inset-0 bg-black/50 backdrop-blur-sm flex items-center justify-center p-4 z-50">
            <motion.div 
              initial={{ scale: 0.9, opacity: 0 }}
              animate={{ scale: 1, opacity: 1 }}
              exit={{ scale: 0.9, opacity: 0 }}
              className="bg-white rounded-3xl p-8 w-[95%] max-w-lg shadow-2xl max-h-[90vh] overflow-y-auto"
            >
              <div className="flex justify-between items-center mb-6">
                <h3 className="text-2xl font-bold text-slate-900">Editar Material</h3>
                <button onClick={() => setEditingItem(null)} className="p-2 bg-slate-100 hover:bg-slate-200 rounded-full text-slate-600 transition-colors">
                  <X size={20} />
                </button>
              </div>
              <form onSubmit={handleEdit} className="space-y-6">
                <div className="grid grid-cols-1 md:grid-cols-2 gap-4">
                  <div className="md:col-span-2">
                    <label className="block text-xs font-bold text-slate-400 uppercase mb-1 tracking-wider">Nome do Material</label>
                    <input 
                      required
                      className="w-full p-4 bg-slate-50 border border-slate-200 rounded-2xl focus:ring-2 focus:ring-blue-500 outline-none transition-all"
                      value={editingItem.name}
                      onChange={e => setEditingItem({...editingItem, name: e.target.value})}
                    />
                  </div>
                  
                  <div>
                    <label className="block text-xs font-bold text-slate-400 uppercase mb-1 tracking-wider">Categoria</label>
                    <select 
                      className="w-full p-4 bg-slate-50 border border-slate-200 rounded-2xl focus:ring-2 focus:ring-blue-500 outline-none transition-all"
                      value={editingItem.category}
                      onChange={e => setEditingItem({...editingItem, category: e.target.value})}
                    >
                      {categories.map(cat => <option key={cat} value={cat}>{cat}</option>)}
                    </select>
                  </div>

                  <div>
                    <label className="block text-xs font-bold text-slate-400 uppercase mb-1 tracking-wider">Unidade</label>
                    <select 
                      className="w-full p-4 bg-slate-50 border border-slate-200 rounded-2xl focus:ring-2 focus:ring-blue-500 outline-none transition-all"
                      value={editingItem.unit}
                      onChange={e => setEditingItem({...editingItem, unit: e.target.value})}
                    >
                      {units.map(u => <option key={u} value={u}>{u}</option>)}
                    </select>
                  </div>

                  <div>
                    <label className="block text-xs font-bold text-slate-400 uppercase mb-1 tracking-wider">Quantidade Atual</label>
                    <input 
                      type="number"
                      required
                      className="w-full p-4 bg-slate-50 border border-slate-200 rounded-2xl focus:ring-2 focus:ring-blue-500 outline-none transition-all font-mono"
                      value={editingItem.quantity}
                      onChange={e => setEditingItem({...editingItem, quantity: Number(e.target.value)})}
                    />
                  </div>

                  <div>
                    <label className="block text-xs font-bold text-slate-400 uppercase mb-1 tracking-wider">Mínimo de Segurança</label>
                    <input 
                      type="number"
                      required
                      className="w-full p-4 bg-slate-50 border border-slate-200 rounded-2xl focus:ring-2 focus:ring-blue-500 outline-none transition-all font-mono"
                      value={editingItem.minQuantity}
                      onChange={e => setEditingItem({...editingItem, minQuantity: Number(e.target.value)})}
                    />
                  </div>

                  <div className="md:col-span-2">
                    <label className="block text-xs font-bold text-slate-400 uppercase mb-1 tracking-wider">Fornecedor</label>
                    <input 
                      required
                      className="w-full p-4 bg-slate-50 border border-slate-200 rounded-2xl focus:ring-2 focus:ring-blue-500 outline-none transition-all"
                      value={editingItem.supplier}
                      onChange={e => setEditingItem({...editingItem, supplier: e.target.value})}
                    />
                  </div>
                </div>

                <div className="flex gap-3 pt-4">
                  <button 
                    type="button"
                    onClick={() => setEditingItem(null)}
                    className="flex-1 p-4 bg-slate-100 text-slate-600 rounded-2xl font-bold hover:bg-slate-200 transition-all"
                  >
                    Cancelar
                  </button>
                  <button 
                    type="submit" 
                    className="flex-[2] bg-blue-600 text-white p-4 rounded-2xl font-bold hover:bg-blue-700 transition-all shadow-lg shadow-blue-100"
                  >
                    Atualizar Material
                  </button>
                </div>
              </form>
            </motion.div>
          </div>
        )}
      </AnimatePresence>

      <AnimatePresence>
        {itemToDeleteStock && (
          <div className="fixed inset-0 bg-black/50 backdrop-blur-sm flex items-center justify-center p-4 z-50">
            <motion.div 
              initial={{ scale: 0.9, opacity: 0 }}
              animate={{ scale: 1, opacity: 1 }}
              exit={{ scale: 0.9, opacity: 0 }}
              className="bg-white rounded-3xl p-8 w-[95%] max-w-sm shadow-2xl max-h-[90vh] overflow-y-auto"
            >
              <div className="flex justify-between items-center mb-6">
                <h3 className="text-xl font-bold text-red-600">Excluir Material</h3>
                <button onClick={() => setItemToDeleteStock(null)} className="p-2 bg-slate-100 hover:bg-slate-200 rounded-full text-slate-600 transition-colors">
                  <X size={20} />
                </button>
              </div>
              <div className="space-y-4">
                <p className="text-sm text-slate-600">Tem certeza que deseja excluir <strong>{itemToDeleteStock.name}</strong> do estoque?</p>
                <div className="flex gap-3">
                  <button 
                    key="cancel-del"
                    onClick={() => setItemToDeleteStock(null)}
                    className="flex-1 p-4 bg-slate-100 text-slate-600 rounded-2xl font-bold hover:bg-slate-200 transition-all"
                  >
                    Não
                  </button>
                  <button 
                    key="confirm-del"
                    onClick={handleDeleteStock}
                    className="flex-1 bg-red-600 text-white p-4 rounded-2xl font-bold hover:bg-red-700 transition-all shadow-lg shadow-red-100"
                  >
                    Sim, Excluir
                  </button>
                </div>
              </div>
            </motion.div>
          </div>
        )}
      </AnimatePresence>

      <AnimatePresence>
        {showAdd && (
          <div className="fixed inset-0 bg-black/50 backdrop-blur-sm flex items-center justify-center p-4 z-50">
            <motion.div 
              initial={{ scale: 0.9, opacity: 0 }}
              animate={{ scale: 1, opacity: 1 }}
              exit={{ scale: 0.9, opacity: 0 }}
              className="bg-white rounded-3xl p-8 w-[95%] max-w-lg shadow-2xl max-h-[90vh] overflow-y-auto"
            >
              <div className="flex justify-between items-center mb-6">
                <h3 className="text-2xl font-bold text-slate-900">Novo Material</h3>
                <button onClick={() => setShowAdd(false)} className="p-2 bg-slate-100 hover:bg-slate-200 rounded-full text-slate-600 transition-colors">
                  <X size={20} />
                </button>
              </div>
              <form onSubmit={handleAdd} className="space-y-6">
                <div className="grid grid-cols-1 md:grid-cols-2 gap-4">
                  <div className="md:col-span-2">
                    <label className="block text-xs font-bold text-slate-400 uppercase mb-1 tracking-wider">Nome do Material</label>
                    <input 
                      required
                      className="w-full p-4 bg-slate-50 border border-slate-200 rounded-2xl focus:ring-2 focus:ring-blue-500 outline-none transition-all"
                      value={newItem.name}
                      onChange={e => setNewItem({...newItem, name: e.target.value})}
                      placeholder="Ex: Polietileno Virgem"
                    />
                  </div>
                  
                  <div>
                    <label className="block text-xs font-bold text-slate-400 uppercase mb-1 tracking-wider">Categoria</label>
                    <select 
                      className="w-full p-4 bg-slate-50 border border-slate-200 rounded-2xl focus:ring-2 focus:ring-blue-500 outline-none transition-all"
                      value={newItem.category}
                      onChange={e => setNewItem({...newItem, category: e.target.value})}
                    >
                      {categories.map(cat => <option key={cat} value={cat}>{cat}</option>)}
                    </select>
                  </div>

                  <div>
                    <label className="block text-xs font-bold text-slate-400 uppercase mb-1 tracking-wider">Unidade</label>
                    <select 
                      className="w-full p-4 bg-slate-50 border border-slate-200 rounded-2xl focus:ring-2 focus:ring-blue-500 outline-none transition-all"
                      value={newItem.unit}
                      onChange={e => setNewItem({...newItem, unit: e.target.value})}
                    >
                      {units.map(u => <option key={u} value={u}>{u}</option>)}
                    </select>
                  </div>

                  <div>
                    <label className="block text-xs font-bold text-slate-400 uppercase mb-1 tracking-wider">Quantidade Atual</label>
                    <input 
                      type="number"
                      required
                      className="w-full p-4 bg-slate-50 border border-slate-200 rounded-2xl focus:ring-2 focus:ring-blue-500 outline-none transition-all font-mono"
                      value={newItem.quantity}
                      onChange={e => setNewItem({...newItem, quantity: Number(e.target.value)})}
                    />
                  </div>

                  <div>
                    <label className="block text-xs font-bold text-slate-400 uppercase mb-1 tracking-wider">Mínimo de Segurança</label>
                    <input 
                      type="number"
                      required
                      className="w-full p-4 bg-slate-50 border border-slate-200 rounded-2xl focus:ring-2 focus:ring-blue-500 outline-none transition-all font-mono"
                      value={newItem.minQuantity}
                      onChange={e => setNewItem({...newItem, minQuantity: Number(e.target.value)})}
                    />
                  </div>

                  <div className="md:col-span-2">
                    <label className="block text-xs font-bold text-slate-400 uppercase mb-1 tracking-wider">Fornecedor</label>
                    <input 
                      required
                      className="w-full p-4 bg-slate-50 border border-slate-200 rounded-2xl focus:ring-2 focus:ring-blue-500 outline-none transition-all"
                      value={newItem.supplier}
                      onChange={e => setNewItem({...newItem, supplier: e.target.value})}
                      placeholder="Nome da empresa fornecedora"
                    />
                  </div>
                </div>

                <div className="flex gap-3 pt-4">
                  <button 
                    type="button"
                    onClick={() => setShowAdd(false)}
                    className="flex-1 p-4 bg-slate-100 text-slate-600 rounded-2xl font-bold hover:bg-slate-200 transition-all"
                  >
                    Cancelar
                  </button>
                  <button 
                    type="submit" 
                    className="flex-[2] bg-blue-600 text-white p-4 rounded-2xl font-bold hover:bg-blue-700 transition-all shadow-lg shadow-blue-100"
                  >
                    Salvar no Estoque
                  </button>
                </div>
              </form>
            </motion.div>
          </div>
        )}
      </AnimatePresence>
    </div>
  );
};

const Clients = ({ clients, onAdd }: { clients: Client[], onAdd: (data: any) => void }) => {
  const [showAdd, setShowAdd] = useState(false);
  const [searchTerm, setSearchTerm] = useState('');
  const [newClient, setNewClient] = useState({
    name: '', fantasyName: '', cnpj: '', address: '', cep: '', city: '', phone: '', email: ''
  });

  const handleAdd = async (e: React.FormEvent) => {
    e.preventDefault();
    await onAdd(newClient);
    setShowAdd(false);
    setNewClient({ name: '', fantasyName: '', cnpj: '', address: '', cep: '', city: '', phone: '', email: '' });
  };

  const filteredClients = clients.filter(c => 
    c.name.toLowerCase().includes(searchTerm.toLowerCase()) || 
    c.cnpj.includes(searchTerm)
  );

  return (
    <div className="space-y-6">
      <div className="flex flex-col md:flex-row justify-between items-start md:items-center gap-4">
        <div>
          <h2 className="text-2xl font-bold text-slate-900">Clientes</h2>
          <p className="text-slate-500 text-sm">Gerenciamento de carteira de clientes da SouPlastic.</p>
        </div>
        <button 
          onClick={() => setShowAdd(true)}
          className="bg-blue-600 hover:bg-blue-700 text-white px-6 py-3 rounded-2xl flex items-center gap-2 transition-all shadow-lg shadow-blue-100 font-bold"
        >
          <Plus size={20} /> Novo Cliente
        </button>
      </div>

      <div className="bg-white p-4 rounded-2xl border border-slate-100 shadow-sm">
        <div className="relative">
          <Search className="absolute left-4 top-1/2 -translate-y-1/2 text-slate-400" size={20} />
          <input 
            type="text"
            placeholder="Buscar por nome ou CNPJ..."
            className="w-full pl-12 pr-4 py-3 bg-slate-50 border border-slate-200 rounded-xl outline-none focus:ring-2 focus:ring-blue-500 transition-all"
            value={searchTerm}
            onChange={e => setSearchTerm(e.target.value)}
          />
        </div>
      </div>

      <div className="grid grid-cols-1 md:grid-cols-2 lg:grid-cols-3 gap-6">
        {filteredClients.map(client => (
          <motion.div 
            key={`cli-${client.id}`}
            initial={{ opacity: 0, y: 20 }}
            animate={{ opacity: 1, y: 0 }}
            className="bg-white p-6 rounded-3xl border border-slate-100 shadow-sm hover:shadow-md transition-all group"
          >
            <div className="flex items-start justify-between mb-4">
              <div className="w-12 h-12 bg-blue-50 text-blue-600 rounded-2xl flex items-center justify-center font-bold text-xl">
                {client.name.charAt(0)}
              </div>
              <span className="text-[10px] font-black text-slate-300 uppercase tracking-widest">{client.id}</span>
            </div>
            <h4 className="font-bold text-slate-800 text-lg mb-1 group-hover:text-blue-600 transition-colors">{client.name}</h4>
            <p className="text-sm text-slate-400 font-medium mb-4">{client.cnpj}</p>
            
            <div className="space-y-2 pt-4 border-t border-slate-50">
              <div className="flex items-center gap-2 text-sm text-slate-500">
                <div className="w-2 h-2 rounded-full bg-slate-200" />
                <span className="truncate">{client.address}</span>
              </div>
              <div className="flex items-center gap-2 text-sm text-slate-500">
                <div className="w-2 h-2 rounded-full bg-slate-200" />
                <span>{client.phone}</span>
              </div>
            </div>
          </motion.div>
        ))}
      </div>

      <AnimatePresence>
        {showAdd && (
          <div className="fixed inset-0 bg-slate-900/60 backdrop-blur-sm flex items-center justify-center p-4 z-50">
            <motion.div 
              initial={{ scale: 0.9, opacity: 0 }}
              animate={{ scale: 1, opacity: 1 }}
              exit={{ scale: 0.9, opacity: 0 }}
              className="bg-white rounded-[32px] p-8 w-[95%] max-w-md shadow-2xl max-h-[90vh] overflow-y-auto"
            >
              <div className="flex justify-between items-center mb-8">
                <h3 className="text-2xl font-bold text-slate-800">Novo Cliente</h3>
                <button onClick={() => setShowAdd(false)} className="p-2 hover:bg-slate-100 rounded-full transition-colors">
                  <X size={24} />
                </button>
              </div>
              <form onSubmit={handleAdd} className="space-y-5">
                <div className="grid grid-cols-1 md:grid-cols-2 gap-5">
                  <div>
                    <label className="block text-xs font-bold text-slate-400 uppercase mb-2 ml-1">Razão Social / Nome</label>
                    <input 
                      required
                      className="w-full p-4 bg-slate-50 border border-slate-200 rounded-2xl outline-none focus:ring-2 focus:ring-blue-500 transition-all"
                      value={newClient.name}
                      onChange={e => setNewClient({...newClient, name: e.target.value})}
                    />
                  </div>
                  <div>
                    <label className="block text-xs font-bold text-slate-400 uppercase mb-2 ml-1">Nome Fantasia</label>
                    <input 
                      className="w-full p-4 bg-slate-50 border border-slate-200 rounded-2xl outline-none focus:ring-2 focus:ring-blue-500 transition-all"
                      value={newClient.fantasyName}
                      onChange={e => setNewClient({...newClient, fantasyName: e.target.value})}
                    />
                  </div>
                </div>
                <div className="grid grid-cols-1 md:grid-cols-2 gap-5">
                  <div>
                    <label className="block text-xs font-bold text-slate-400 uppercase mb-2 ml-1">CNPJ</label>
                    <input 
                      required
                      className="w-full p-4 bg-slate-50 border border-slate-200 rounded-2xl outline-none focus:ring-2 focus:ring-blue-500 transition-all"
                      value={newClient.cnpj}
                      onChange={e => setNewClient({...newClient, cnpj: e.target.value})}
                    />
                  </div>
                  <div>
                    <label className="block text-xs font-bold text-slate-400 uppercase mb-2 ml-1">E-mail</label>
                    <input 
                      className="w-full p-4 bg-slate-50 border border-slate-200 rounded-2xl outline-none focus:ring-2 focus:ring-blue-500 transition-all"
                      value={newClient.email}
                      onChange={e => setNewClient({...newClient, email: e.target.value})}
                    />
                  </div>
                </div>
                <div>
                  <label className="block text-xs font-bold text-slate-400 uppercase mb-2 ml-1">Endereço</label>
                  <input 
                    required
                    className="w-full p-4 bg-slate-50 border border-slate-200 rounded-2xl outline-none focus:ring-2 focus:ring-blue-500 transition-all"
                    value={newClient.address}
                    onChange={e => setNewClient({...newClient, address: e.target.value})}
                  />
                </div>
                <div className="grid grid-cols-1 md:grid-cols-3 gap-5">
                  <div>
                    <label className="block text-xs font-bold text-slate-400 uppercase mb-2 ml-1">CEP</label>
                    <input 
                      className="w-full p-4 bg-slate-50 border border-slate-200 rounded-2xl outline-none focus:ring-2 focus:ring-blue-500 transition-all"
                      value={newClient.cep}
                      onChange={e => setNewClient({...newClient, cep: e.target.value})}
                    />
                  </div>
                  <div>
                    <label className="block text-xs font-bold text-slate-400 uppercase mb-2 ml-1">Cidade/UF</label>
                    <input 
                      className="w-full p-4 bg-slate-50 border border-slate-200 rounded-2xl outline-none focus:ring-2 focus:ring-blue-500 transition-all"
                      value={newClient.city}
                      onChange={e => setNewClient({...newClient, city: e.target.value})}
                    />
                  </div>
                  <div>
                    <label className="block text-xs font-bold text-slate-400 uppercase mb-2 ml-1">Telefone</label>
                    <input 
                      required
                      className="w-full p-4 bg-slate-50 border border-slate-200 rounded-2xl outline-none focus:ring-2 focus:ring-blue-500 transition-all"
                      value={newClient.phone}
                      onChange={e => setNewClient({...newClient, phone: e.target.value})}
                    />
                  </div>
                </div>
                <button type="submit" className="w-full bg-blue-600 text-white p-5 rounded-2xl font-bold text-lg hover:bg-blue-700 transition-all shadow-lg shadow-blue-100 mt-4">
                  Cadastrar Cliente
                </button>
              </form>
            </motion.div>
          </div>
        )}
      </AnimatePresence>
    </div>
  );
};

const Orders = ({ 
  orders,
  clients,
  products,
  stock,
  production, 
  onAdvanceOP, 
  onRefreshProduction,
  onCreateOrder,
  onDeleteOrder,
  onDeliverOrder,
  onAddItem
}: { 
  orders: Order[],
  clients: Client[],
  products: Product[],
  stock: StockItem[],
  production: ProductionOP[], 
  onAdvanceOP: (op: ProductionOP) => void,
  onRefreshProduction: () => void,
  onCreateOrder: (data: any) => void,
  onDeleteOrder: (id: string) => void,
  onDeliverOrder: (id: string) => Promise<any>,
  onAddItem: (collection: string, data: any) => Promise<any>
}) => {
  const [showAdd, setShowAdd] = useState(false);
  const [showAddProduct, setShowAddProduct] = useState(false);
  const [showAddClient, setShowAddClient] = useState(false);
  const [selectedOrder, setSelectedOrder] = useState<Order | null>(null);
  const [clientSearch, setClientSearch] = useState('');
  const [productSearch, setProductSearch] = useState('');
  const [showClientResults, setShowClientResults] = useState(false);
  const [showProductResults, setShowProductResults] = useState(false);
  const [viewingOP, setViewingOP] = useState<ProductionOP | null>(null);
  const [orderToDelete, setOrderToDelete] = useState<string | null>(null);
  const [isParsingPDF, setIsParsingPDF] = useState(false);
  const [editingItemIdx, setEditingItemIdx] = useState<number | null>(null);
  const [tempEditItem, setTempEditItem] = useState<OrderItem | null>(null);
  const pdfInputRef = useRef<HTMLInputElement>(null);

  const handlePDFImport = async (e: React.ChangeEvent<HTMLInputElement>) => {
    const file = e.target.files?.[0];
    if (!file) return;

    setIsParsingPDF(true);
    const reader = new FileReader();
    const prevClientId = newOrder.clientId; // Guardar valor atual antes do async
    reader.onload = async () => {
      try {
        const typedarray = new Uint8Array(reader.result as ArrayBuffer);
        const pdf = await pdfjsLib.getDocument(typedarray).promise;
        let fullText = "";

        for (let i = 1; i <= pdf.numPages; i++) {
          const page = await pdf.getPage(i);
          const textContent = await page.getTextContent();
          const pageLines: Record<number, {text: string, x: number}[]> = {};
          
          // Agrupar itens por linha Y com tolerância de 5 pixels para evitar quebras em tabelas
          textContent.items.forEach((item: any) => {
            const y = Math.round(item.transform[5]);
            // Encontrar uma chave Y existente dentro de uma pequena margem
            const existingY = Object.keys(pageLines).map(Number).find(key => Math.abs(key - y) <= 5);
            const targetY = existingY !== undefined ? existingY : y;
            
            if (!pageLines[targetY]) pageLines[targetY] = [];
            pageLines[targetY].push({ text: item.str, x: item.transform[4] });
          });
          
          // Ordenar linhas de cima para baixo
          const sortedY = Object.keys(pageLines).map(Number).sort((a, b) => b - a);
          sortedY.forEach(y => {
            // Ordenar itens da esquerda para a direita (X)
            const lineItems = pageLines[y].sort((a, b) => a.x - b.x);
            fullText += lineItems.map(i => i.text).join(" ") + "\n";
          });
        }

        // --- Parsing Determinístico ---
        
        // 1. Cliente (Razão Social)
        // Mais flexível para pegar qualquer coisa após Razão Social
        const clientMatch = fullText.match(/Razão\s+Social[:\s]+([^\n\r]+)/i);
        const extractedClientName = clientMatch ? clientMatch[1].trim() : "";

        // 2. Itens do Pedido
        const parsedItems: OrderItem[] = [];
        const lines = fullText.split("\n");
        let isHeaderFound = false;

        for (const line of lines) {
          const cleanLine = line.trim();
          if (!cleanLine) continue;

          // Detectar cabeçalho com regex flexível (aceita variações de pontos e espaços)
          if (/NOME\s+QTD\.?\s+VR\.?\s+UNIT\.?/i.test(cleanLine)) {
            isHeaderFound = true;
            continue;
          }

          if (isHeaderFound) {
            // Ignorar linhas totais se existirem
            if (cleanLine.toLowerCase().includes("total")) continue;

            const parts = cleanLine.split(/\s+/);
            if (parts.length >= 3) {
              const priceStr = parts.pop()?.replace('.', '').replace(',', '.') || '0';
              const qtyStr = parts.pop()?.replace('.', '').replace(',', '.') || '0';
              const name = parts.join(" ");

              const unitPrice = parseFloat(priceStr);
              const quantity = parseFloat(qtyStr);

              if (!isNaN(unitPrice) && !isNaN(quantity) && name.length > 3) {
                const foundProduct = products.find(p => p.name.toLowerCase().includes(name.toLowerCase()) || name.toLowerCase().includes(p.name.toLowerCase()));
                
                parsedItems.push({
                  productId: foundProduct?.id || 'manual',
                  productName: foundProduct?.name || name,
                  quantity: quantity,
                  unitPrice: unitPrice,
                  calculatedWeight: foundProduct ? (quantity / 1000) * (foundProduct.weightPerThousand || 0) : 0
                });
              }
            }
          }
        }

        if (parsedItems.length > 0) {
          let clientId = prevClientId;
          let clientSearchVal = clientSearch;

          if (extractedClientName) {
            const foundClient = clients.find(c => 
              c.name.toLowerCase().includes(extractedClientName.toLowerCase()) || 
              extractedClientName.toLowerCase().includes(c.name.toLowerCase())
            );
            if (foundClient) {
              clientId = foundClient.id;
              clientSearchVal = foundClient.name;
            } else {
              alert(`Pedido importado! Atenção: Cliente "${extractedClientName}" não encontrado na sua lista.`);
            }
          }

          setNewOrder(prev => ({
            ...prev,
            items: [...prev.items, ...parsedItems],
            clientId: clientId || prev.clientId
          }));
          setClientSearch(clientSearchVal);
          setShowAdd(true); // Abre o modal automaticamente ao importar
          alert(`Sucesso! ${parsedItems.length} itens importados do PDF.`);
        } else {
          alert("Não foi possível identificar itens neste PDF. Verifique se o formato está correto.");
        }

      } catch (err) {
        console.error("Erro ao ler PDF:", err);
        alert("Erro técnico ao processar o PDF. Certifique-se que o arquivo é válido.");
      } finally {
        setIsParsingPDF(false);
        if (e.target) e.target.value = '';
      }
    };
    reader.readAsArrayBuffer(file);
  };

  const [newOrder, setNewOrder] = useState<{
    clientId: string;
    items: OrderItem[];
  }>({
    clientId: '',
    items: []
  });

  const [newClient, setNewClient] = useState({
    name: '', fantasyName: '', cnpj: '', address: '', cep: '', city: '', phone: '', email: ''
  });

  const [newItem, setNewItem] = useState<{
    productId: string;
    quantity: number;
    unitPrice: number;
  }>({
    productId: '',
    quantity: 0,
    unitPrice: 0
  });

  const [newProduct, setNewProduct] = useState<Product>({
    id: '', name: '', type: 'Sacola', width: 0, height: 0, micra: 0, color: '', weightPerThousand: 0, extrusion: '', cutting: '', materialMix: []
  });

  const calculateWeight = (product: Product, quantity: number) => {
    const weight = (quantity / 1000) * (product.weightPerThousand || 0);
    return weight;
  };

  const handleAddItem = () => {
    const product = products.find(p => p.id === newItem.productId);
    if (!product) return;

    const weight = calculateWeight(product, newItem.quantity);
    const item: OrderItem = {
      productId: product.id,
      productName: product.name,
      quantity: newItem.quantity,
      unitPrice: newItem.unitPrice,
      calculatedWeight: typeof weight === 'number' && !isNaN(weight) ? Number(weight.toFixed(2)) : 0
    };

    setNewOrder(prev => ({ ...prev, items: [...prev.items, item] }));
    setNewItem({ productId: '', quantity: 0, unitPrice: 0 });
  };

  const handleAddOrder = async (e: React.FormEvent) => {
    e.preventDefault();
    const client = clients.find(c => c.id === newOrder.clientId);
    if (!client || newOrder.items.length === 0) return;

    await onCreateOrder({
      clientId: client.id,
      clientName: client.name,
      items: newOrder.items
    });
    setShowAdd(false);
    setNewOrder({ clientId: '', items: [] });
  };

  const handleDuplicateOrder = (order: Order) => {
    const client = clients.find(c => c.id === order.clientId);
    setNewOrder({
      clientId: order.clientId,
      items: order.items.map(item => ({ ...item }))
    });
    setClientSearch(client?.name || '');
    setShowAdd(true);
  };

  const handleStartEditItem = (idx: number, item: OrderItem) => {
    setEditingItemIdx(idx);
    setTempEditItem({ ...item });
  };

  const handleSaveEditItem = () => {
    if (editingItemIdx === null || !tempEditItem) return;
    
    const product = products.find(p => p.id === tempEditItem.productId);
    const weight = product ? (tempEditItem.quantity / 1000) * (product.weightPerThousand || 0) : tempEditItem.calculatedWeight;

    const updatedItem = {
      ...tempEditItem,
      calculatedWeight: typeof weight === 'number' && !isNaN(weight) ? Number(weight.toFixed(2)) : tempEditItem.calculatedWeight
    };

    setNewOrder(prev => ({
      ...prev,
      items: prev.items.map((it, i) => i === editingItemIdx ? updatedItem : it)
    }));
    setEditingItemIdx(null);
    setTempEditItem(null);
  };

  const handleDeleteOrder = async (id: string) => {
    await onDeleteOrder(id);
    if (selectedOrder?.id === id) setSelectedOrder(null);
    setOrderToDelete(null);
  };

  const handleDeliver = async (orderId: string) => {
    try {
      const deliveredOPs = await onDeliverOrder(orderId.toString());
      alert(`${deliveredOPs.length} itens entregues com sucesso!`);
      
      const order = orders.find(o => o.id === orderId);
      const resData = { items: deliveredOPs, deliveredCount: deliveredOPs.length };
      // Gerar Nota de Entrega Profissional
      const doc = new jsPDF();
      const client = clients.find(c => c.id === order?.clientId);
      const pageWidth = doc.internal.pageSize.getWidth();
      const margin = 15;

      // --- Header ---
      // Logo (Simple representation)
      doc.setFillColor(0, 102, 204); // Blue
      doc.roundedRect(margin, 10, 15, 15, 3, 3, 'F');
      doc.setTextColor(255, 255, 255);
      doc.setFontSize(12);
      doc.setFont("helvetica", "bold");
      doc.text("S", margin + 7.5, 20, { align: "center" });

      doc.setTextColor(0, 0, 0);
      doc.setFontSize(14);
      doc.text("SOUPLASTIC", margin + 20, 18);
      doc.setFontSize(8);
      doc.setFont("helvetica", "normal");
      doc.text("CNPJ: 21.294.666/0001-70", margin + 20, 23);
      doc.text("RUA AMARO LEITE, 168 - SOCORRO", margin + 20, 27);
      doc.text("São Paulo/SP - CEP: 04763-060", margin + 20, 31);

      doc.setFontSize(9);
      doc.text("(11) 2615-4999", pageWidth - margin, 18, { align: "right" });
      doc.text("souza@souplastic.com.br", pageWidth - margin, 23, { align: "right" });
      doc.setFont("helvetica", "bold");
      doc.text("Vendedor: Veronica Araujo", pageWidth - margin, 28, { align: "right" });

      // --- Order Info Bar ---
      doc.setFillColor(240, 240, 240);
      doc.rect(margin, 38, pageWidth - (margin * 2), 8, 'F');
      doc.setFontSize(10);
      doc.setTextColor(0, 0, 0);
      doc.text(`PEDIDO Nº ${orderId}`, pageWidth / 2, 43.5, { align: "center" });
      doc.text(new Date().toLocaleDateString('pt-BR'), pageWidth - margin - 2, 43.5, { align: "right" });

      // --- Delivery Date Bar ---
      doc.setFillColor(240, 240, 240);
      doc.rect(margin, 48, pageWidth - (margin * 2), 8, 'F');
      doc.setFont("helvetica", "bold");
      doc.text(`PRAZO DE ENTREGA: ${new Date(order?.date || '').toLocaleDateString('pt-BR')}`, margin + 2, 53.5);

      // --- Dados do Cliente ---
      doc.setFillColor(230, 230, 230);
      doc.rect(margin, 58, pageWidth - (margin * 2), 6, 'F');
      doc.text("DADOS DO CLIENTE", margin + 2, 62.5);

      autoTable(doc, {
        startY: 64,
        margin: { left: margin, right: margin },
        theme: 'grid',
        styles: { fontSize: 8, cellPadding: 2 },
        columnStyles: {
          0: { fontStyle: 'bold', cellWidth: 30 },
          1: { cellWidth: 60 },
          2: { fontStyle: 'bold', cellWidth: 30 },
          3: { cellWidth: 60 },
        },
        body: [
          ["Razão social:", client?.name || "", "Nome fantasia:", client?.fantasyName || client?.name || ""],
          ["CNPJ/CPF:", client?.cnpj || "", "Endereço:", client?.address || ""],
          ["CEP:", client?.cep || "00000-000", "Cidade/UF:", client?.city || "São Paulo/SP"],
          ["Telefone:", client?.phone || "", "E-mail:", client?.email || "contato@cliente.com.br"]
        ]
      });

      // --- Produtos ---
      const finalY = (doc as any).lastAutoTable.finalY + 5;
      doc.setFillColor(230, 230, 230);
      doc.rect(margin, finalY, pageWidth - (margin * 2), 6, 'F');
      doc.text("PRODUTOS", margin + 2, finalY + 4.5);

      const tableData = resData.items.map((item: any) => {
        // Obter unitPrice do item original do pedido correspondente
        // opId é gerado como OP-{orderId}-{idx}
        const opIdParts = item.id.split('-');
        const itemIdx = parseInt(opIdParts[opIdParts.length - 1]);
        const orderItem = order?.items[itemIdx];
        const unitPrice = orderItem?.unitPrice || 0;
        
        const subtotal = (item.finishedQuantity || item.quantity) * unitPrice;
        return [
          item.productId || "N/A",
          item.productName,
          (item.finishedQuantity || item.quantity).toLocaleString('pt-BR', { minimumFractionDigits: 2 }),
          unitPrice.toLocaleString('pt-BR', { minimumFractionDigits: 2 }),
          subtotal.toLocaleString('pt-BR', { minimumFractionDigits: 2 })
        ];
      });

      autoTable(doc, {
        startY: finalY + 6,
        margin: { left: margin, right: margin },
        head: [['CÓDIGO', 'DESCRIÇÃO', 'QTD', 'P. UNIT', 'TOTAL (R$)']],
        body: tableData,
        theme: 'striped',
        headStyles: { fillColor: [0, 102, 204], textColor: 255 },
        styles: { fontSize: 8 }
      });

      const totalY = (doc as any).lastAutoTable.finalY + 10;
      doc.setFontSize(10);
      doc.setFont("helvetica", "bold");
      const totalOrderValue = resData.items.reduce((acc: number, item: any) => {
        const opIdParts = item.id.split('-');
        const itemIdx = parseInt(opIdParts[opIdParts.length - 1]);
        const orderItem = order?.items[itemIdx];
        const unitPrice = orderItem?.unitPrice || 0;
        return acc + ((item.finishedQuantity || item.quantity) * unitPrice);
      }, 0);
      doc.text(`VALOR TOTAL: R$ ${totalOrderValue.toLocaleString('pt-BR', { minimumFractionDigits: 2 })}`, pageWidth - margin, totalY, { align: "right" });

      doc.setFontSize(8);
      doc.setFont("helvetica", "normal");
      doc.text("Declaramos ter recebido os produtos constantes desta nota de entrega.", margin, totalY + 15);
      doc.line(margin, totalY + 30, margin + 80, totalY + 30);
      doc.text("ASSINATURA DO RECEBEDOR", margin + 40, totalY + 34, { align: "center" });

      doc.save(`Entrega_Pedido_${orderId}.pdf`);
    } catch (err: any) {
      alert(err.message);
    }
  };

  const handleAddProduct = async (e: React.FormEvent) => {
    e.preventDefault();
    await onAddItem('products', { ...newProduct, density: 0.92 });
    setShowAddProduct(false);
    setNewProduct({ id: '', name: '', type: 'Sacola', width: 0, height: 0, micra: 0, color: '', weightPerThousand: 0, extrusion: '', cutting: '', materialMix: [] });
  };

  const handleAddClient = async (e: React.FormEvent) => {
    e.preventDefault();
    await onAddItem('clients', newClient);
    setShowAddClient(false);
    setNewClient({ name: '', fantasyName: '', cnpj: '', address: '', cep: '', city: '', phone: '', email: '' });
  };

  const downloadOPs = (orderId: string) => {
    const orderOPs = production.filter(p => String(p.orderId) === String(orderId));
    if (orderOPs.length === 0) return alert('Nenhuma OP encontrada para este pedido.');

    orderOPs.forEach((op) => {
      const doc = new jsPDF() as any;
      const product = products.find(p => p.id === op.productId);
      
      // Page setup
      const pageWidth = doc.internal.pageSize.getWidth();
      const margin = 10;
      const contentWidth = pageWidth - (margin * 2);
      
      // Header Box
      doc.setDrawColor(0);
      doc.setLineWidth(0.5);
      doc.rect(margin, margin, contentWidth, 20);
      doc.setFontSize(16);
      doc.setFont("helvetica", "bold");
      doc.text("ORDEM DE PRODUÇÃO (OP)", pageWidth / 2, margin + 12, { align: "center" });
      
      // Logo Placeholder
      doc.setFontSize(14);
      doc.text("SOUPLASTIC", margin + 5, margin + 12);
      
      let y = margin + 20;
      
      // Info Grid 1
      doc.rect(margin, y, contentWidth, 15);
      doc.setFontSize(10);
      doc.text(`Cliente: ${op.client}`, margin + 2, y + 6);
      doc.text(`Data: ${new Date().toLocaleDateString('pt-BR')}`, margin + contentWidth - 40, y + 6);
      doc.line(margin + (contentWidth * 0.7), y, margin + (contentWidth * 0.7), y + 15);
      
      y += 15;
      doc.rect(margin, y, contentWidth, 15);
      doc.text(`Solicitante: VERONICA`, margin + 2, y + 6);
      doc.text(`Assi:`, margin + (contentWidth * 0.4), y + 6);
      doc.text(`PREVISAO:`, margin + (contentWidth * 0.7), y + 6);
      doc.line(margin + (contentWidth * 0.38), y, margin + (contentWidth * 0.38), y + 15);
      doc.line(margin + (contentWidth * 0.68), y, margin + (contentWidth * 0.68), y + 15);
      
      y += 15;
      // Layout / Impressão / Aprovado
      doc.setFillColor(230, 230, 230);
      doc.rect(margin, y, contentWidth, 10, 'F');
      doc.rect(margin, y, contentWidth, 10);
      doc.setFontSize(9);
      doc.text("Layout", margin + (contentWidth * 0.15), y + 7, { align: "center" });
      doc.text("Impressão", margin + (contentWidth * 0.45), y + 7, { align: "center" });
      doc.text("APROVADO C/ RELEITURA", margin + (contentWidth * 0.8), y + 7, { align: "center" });
      doc.line(margin + (contentWidth * 0.3), y, margin + (contentWidth * 0.3), y + 10);
      doc.line(margin + (contentWidth * 0.6), y, margin + (contentWidth * 0.6), y + 10);
      
      y += 10;
      // Aprovado / Negado checkboxes
      doc.rect(margin, y, contentWidth, 15);
      doc.text("APROVADO", margin + (contentWidth * 0.7), y + 6);
      doc.rect(margin + (contentWidth * 0.7) + 20, y + 2, 5, 5);
      doc.text("NEGADO", margin + (contentWidth * 0.85), y + 6);
      doc.rect(margin + (contentWidth * 0.85) + 15, y + 2, 5, 5);
      
      y += 15;
      // Observações do Pedido Header
      doc.setFillColor(200, 200, 200);
      doc.rect(margin, y, contentWidth, 8, 'F');
      doc.rect(margin, y, contentWidth, 8);
      doc.text("OBSERVAÇÕES DO PEDIDO", pageWidth / 2, y + 6, { align: "center" });
      
      y += 8;
      // Bobina Table
      const bobinaData = [
        ["BOBINA 01:", "", "", "BOBINA 05:", "", "", ""],
        ["BOBINA 02:", "", "", "BOBINA 06:", "", "", ""],
        ["BOBINA 03:", "", "", "BOBINA 07:", "", "", ""],
        ["BOBINA 04:", "", "", "BOBINA 08:", "", "", ""]
      ];
      
      autoTable(doc, {
        startY: y,
        margin: { left: margin, right: margin },
        head: [['', 'KG', 'EXTRUSOR', '', 'KG', 'EXTRUSOR', 'OBSERVAÇÃO']],
        body: bobinaData,
        theme: 'grid',
        styles: { fontSize: 8, cellPadding: 2 },
        headStyles: { fillColor: [230, 230, 230], textColor: 0, fontStyle: 'bold' },
        columnStyles: {
          0: { cellWidth: 25 },
          1: { cellWidth: 15 },
          2: { cellWidth: 25 },
          3: { cellWidth: 25 },
          4: { cellWidth: 15 },
          5: { cellWidth: 25 },
          6: { cellWidth: 'auto' }
        }
      });
      
      y = (doc as any).lastAutoTable.finalY + 5;
      
      // Descrição do Pedido Header
      doc.setFillColor(200, 200, 200);
      doc.rect(margin, y, contentWidth, 8, 'F');
      doc.rect(margin, y, contentWidth, 8);
      doc.text("DESCRIÇÃO DO PEDIDO", pageWidth / 2, y + 6, { align: "center" });
      
      y += 8;
      // Descrição Grid
      doc.rect(margin, y, contentWidth, 40);
      doc.text(`Quantidade: ${op.quantity} ${product?.type || ''}`, margin + 2, y + 6);
      
      // Material Mix with Pigments
      const mixText = op.materialMix?.map(m => {
        const s = stock.find(item => item.id === m.materialId);
        return `${s?.name} (${m.percentage}%)`;
      }).join(', ') || 'HD';
      
      doc.text(`MATERIAL: ${mixText}`, margin + (contentWidth * 0.4), y + 6);
      doc.text(`Biodegradável:`, margin + (contentWidth * 0.75), y + 6);
      
      doc.line(margin, y + 10, margin + contentWidth, y + 10);
      doc.text(`Modelo: ${product?.name || ''}`, margin + 2, y + 16);
      doc.text(`Modelo:`, margin + (contentWidth * 0.65), y + 16);
      
      doc.line(margin, y + 20, margin + contentWidth, y + 20);
      doc.text(`Extrusão: ${op.extrusion || product?.extrusion || ''}`, margin + 2, y + 26);
      doc.text(`ESPESSURA: ${product?.micra || ''}`, margin + (contentWidth * 0.4), y + 26);
      doc.text(`Corte: ${op.cutting || product?.cutting || ''}`, margin + (contentWidth * 0.7), y + 26);
      
      doc.line(margin, y + 30, margin + contentWidth, y + 30);
      doc.text(`Cor da Sacola: ${product?.color || ''}`, margin + 2, y + 36);
      doc.text(`${op.targetWeight} KG`, margin + (contentWidth * 0.4), y + 36);
      doc.text(`Tipo de Solda:`, margin + (contentWidth * 0.65), y + 36);
      
      y += 40;
      doc.rect(margin, y, contentWidth, 10);
      doc.text(`COR FRENTE:`, margin + 2, y + 7);
      
      y += 10;
      doc.rect(margin, y, contentWidth, 10);
      doc.text(`SANFONA=`, margin + 2, y + 7);
      doc.text(`PUNHO=`, margin + (contentWidth * 0.3), y + 7);
      doc.text(`Boca=`, margin + (contentWidth * 0.5), y + 7);
      doc.text(`BOBINA =`, margin + (contentWidth * 0.7), y + 7);
      doc.text(`TUBULAR`, margin + (contentWidth * 0.85), y + 7);
      
      // Production Sections
      const sections = [
        { title: "Extrusão- Informar a quantidade", fields: ["Data Inicio: / /", "Extrusor :", "Data Fim: / /", "Quantidade:"] },
        { title: "Impressor- Informar a quantidade", fields: ["Data Inicio: / /", "Impressor:", "Data Fim: / /", "Quantidade:"] },
        { title: "Corte e Solda- Informar a quantidade", fields: ["Data Inicio: / /", "Operador :", "Data Fim: / /", "Quantidade:"] },
        { title: "Empacotamento- Informar a quantidade", fields: ["Data Inicio: / /", "Operador :", "Data Fim: / /", "Quantidade:"] }
      ];
      
      sections.forEach(section => {
        y += 10;
        doc.setFillColor(230, 230, 230);
        doc.rect(margin, y, contentWidth, 6, 'F');
        doc.rect(margin, y, contentWidth, 6);
        doc.text(section.title, pageWidth / 2, y + 4.5, { align: "center" });
        
        y += 6;
        doc.rect(margin, y, contentWidth, 15);
        doc.text(section.fields[0], margin + 2, y + 6);
        doc.text(section.fields[1], margin + (contentWidth * 0.3), y + 6);
        doc.text(section.fields[2], margin + 2, y + 12);
        doc.text(section.fields[3], margin + (contentWidth * 0.3), y + 12);
        doc.text("OBS:", margin + (contentWidth * 0.7), y + 9);
        doc.line(margin + (contentWidth * 0.28), y, margin + (contentWidth * 0.28), y + 15);
        doc.line(margin + (contentWidth * 0.68), y, margin + (contentWidth * 0.68), y + 15);
      });
      
      // Footer
      y += 20;
      doc.setFontSize(8);
      doc.text("* Esse documento precisar ser devolvido ao Escritorio com os campos preenchidos conforme solicitado acima.", margin, y);
      
      doc.save(`OP_${op.id}_${op.productName}.pdf`);
    });
  };

  return (
    <div className="space-y-6">
      <div className="flex justify-between items-center">
        <div>
          <h2 className="text-2xl font-bold text-slate-900">Pedidos</h2>
          <p className="text-slate-500 text-sm">Gerencie os pedidos e o catálogo de produtos.</p>
        </div>
        <div className="flex gap-2">
          <button 
            onClick={() => pdfInputRef.current?.click()}
            disabled={isParsingPDF}
            className="bg-amber-100 hover:bg-amber-200 text-amber-700 px-4 py-2 rounded-xl flex items-center gap-2 transition-all font-bold text-sm border border-amber-200 shadow-sm"
          >
            {isParsingPDF ? <Loader2 size={18} className="animate-spin" /> : <FileText size={18} />}
            {isParsingPDF ? 'Lendo...' : 'Importar PDF'}
          </button>
          <input 
            type="file" 
            accept="application/pdf" 
            className="hidden" 
            ref={pdfInputRef} 
            onChange={handlePDFImport} 
          />
          <button onClick={() => setShowAddProduct(true)} className="bg-slate-100 hover:bg-slate-200 text-slate-700 px-4 py-2 rounded-xl flex items-center gap-2 transition-colors font-bold text-sm">
            <Plus size={18} /> Novo Produto
          </button>
          <button onClick={() => setShowAdd(true)} className="bg-blue-600 hover:bg-blue-700 text-white px-4 py-2 rounded-xl flex items-center gap-2 transition-colors font-bold text-sm shadow-lg shadow-blue-100">
            <Plus size={18} /> Novo Pedido
          </button>
        </div>
      </div>

      <div className="grid grid-cols-1 md:grid-cols-2 lg:grid-cols-3 gap-6">
        {(orders || []).map(order => {
          const orderOPs = (production || []).filter(p => String(p.orderId) === String(order.id));
          const totalOrdered = orderOPs.reduce((acc, p) => acc + (p.quantity || 0), 0);
          const totalFinished = orderOPs.reduce((acc, p) => acc + (p.finishedQuantity || 0), 0);
          const percentage = totalOrdered > 0 ? Math.round((totalFinished / totalOrdered) * 100) : 0;
          
          const allReady = (percentage >= 100 && totalOrdered > 0) || (orderOPs.length > 0 && orderOPs.every(p => p.status === 'Finalizado' || p.status === 'Entregue'));
          
          return (
            <motion.div 
              key={order.id} 
              initial={{ opacity: 0, y: 10 }} 
              animate={{ opacity: 1, y: 0 }} 
              className={`p-6 rounded-[32px] shadow-sm border transition-all cursor-pointer group relative ${
                allReady ? 'bg-emerald-50/50 border-emerald-100 shadow-emerald-50' : 'bg-white border-slate-100 hover:shadow-md'
              }`}
              onClick={() => setSelectedOrder(order)}
            >
              <div className="flex justify-between items-start mb-4">
                <div>
                  <span className="text-[10px] font-black text-slate-300 uppercase tracking-widest">#{order.id}</span>
                  <h4 className="font-bold text-slate-800 group-hover:text-blue-600 transition-colors">{order.clientName}</h4>
                  <p className="text-xs text-slate-400 font-medium">{new Date(order.date).toLocaleDateString('pt-BR')}</p>
                </div>
                <div className="flex flex-col items-end gap-1">
                  <div className={`text-[10px] font-black px-2 py-0.5 rounded-lg ${
                    allReady ? 'bg-emerald-100 text-emerald-600' : 'bg-blue-50 text-blue-600'
                  }`}>
                    {percentage}% {allReady ? 'PRONTO' : 'CONCLUÍDO'}
                  </div>
                </div>
              </div>
              
              {/* Progress Bar */}
              <div className="w-full h-1.5 bg-slate-100 rounded-full overflow-hidden mb-4">
                <motion.div 
                  initial={{ width: 0 }}
                  animate={{ width: `${percentage}%` }}
                  className={`h-full ${allReady ? 'bg-emerald-500' : 'bg-blue-600'}`}
                />
              </div>
              
              <div className="flex justify-between items-end mt-2">
                <div>
                  <p className="text-xs font-bold text-slate-400 uppercase">Valor Total</p>
                  <p className="text-xl font-black text-slate-900">R$ {order.totalValue.toLocaleString('pt-BR')}</p>
                </div>
                <div className="flex gap-2">
                  <button 
                    onClick={(e) => { e.stopPropagation(); handleDuplicateOrder(order); }}
                    className="p-2 bg-slate-50 text-slate-400 hover:bg-blue-50 hover:text-blue-600 rounded-xl transition-all"
                    title="Duplicar Pedido"
                  >
                    <Copy size={18} />
                  </button>
                  <button 
                    onClick={(e) => { e.stopPropagation(); downloadOPs(order.id); }}
                    className="p-2 bg-slate-50 text-slate-400 hover:bg-blue-50 hover:text-blue-600 rounded-xl transition-all"
                    title="Baixar OPs"
                  >
                    <FileDown size={18} />
                  </button>
                  <button 
                    onClick={(e) => { e.stopPropagation(); setOrderToDelete(order.id); }}
                    className="p-2 bg-slate-50 text-slate-400 hover:bg-red-50 hover:text-red-600 rounded-xl transition-all"
                    title="Excluir Pedido"
                  >
                    <Trash2 size={18} />
                  </button>
                </div>
              </div>
            </motion.div>
          );
        })}
      </div>

      {/* Modal Detalhes do Pedido */}
      <AnimatePresence>
        {selectedOrder && (
          <div className="fixed inset-0 bg-slate-900/60 backdrop-blur-sm flex items-center justify-center p-4 z-50 overflow-y-auto" onClick={() => setSelectedOrder(null)}>
            <motion.div 
              initial={{ scale: 0.9, opacity: 0 }} 
              animate={{ scale: 1, opacity: 1 }} 
              exit={{ scale: 0.9, opacity: 0 }} 
              className="bg-white rounded-3xl p-6 md:p-10 w-[95%] max-w-4xl shadow-2xl my-8 relative max-h-[90vh] overflow-y-auto"
              onClick={e => e.stopPropagation()}
            >
              <div className="flex justify-between items-start mb-10">
                <div>
                  <span className="text-xs font-black text-slate-300 uppercase tracking-widest">Detalhes do Pedido #{selectedOrder.id}</span>
                  <h3 className="text-3xl font-black text-slate-800">{selectedOrder.clientName}</h3>
                  <p className="text-slate-400 font-medium">{new Date(selectedOrder.date).toLocaleString('pt-BR')}</p>
                </div>
                <button onClick={() => setSelectedOrder(null)} className="p-3 hover:bg-slate-100 rounded-full transition-colors">
                  <X size={32} className="text-slate-400" />
                </button>
              </div>

              <div className="space-y-6">
                <h5 className="font-bold text-slate-800 uppercase text-xs tracking-widest">Itens e Status de Produção</h5>
                <div className="space-y-3">
                  {(selectedOrder.items || []).map((item, idx) => {
                    const opId = `OP-${selectedOrder.id}-${idx}`;
                    const itemOP = (production || []).find(p => p.id === opId);
                    
                    return (
                      <div key={`order-item-${selectedOrder.id}-${idx}`} className={`p-6 rounded-3xl border flex flex-col md:flex-row md:items-center justify-between gap-4 transition-all ${
                        itemOP?.status === 'Finalizado' || itemOP?.status === 'Entregue'
                          ? 'bg-emerald-50/50 border-emerald-100'
                          : 'bg-slate-50 border-slate-100'
                      }`}>
                        <div className="flex items-center gap-4">
                          <div className="w-12 h-12 bg-white rounded-2xl flex items-center justify-center border border-slate-200 font-black text-slate-300">
                            {idx + 1}
                          </div>
                          <div>
                            <p className="font-bold text-slate-800">{item.productName}</p>
                            <div className="flex items-center gap-2 text-xs font-medium">
                              <span className="text-slate-500">{item.quantity} un pedido</span>
                              {itemOP?.finishedQuantity !== undefined && (
                                <span className="text-blue-600 font-bold">• {itemOP.finishedQuantity} un finalizado</span>
                              )}
                              <span className="text-slate-400">• {item.calculatedWeight}kg • R$ {item.unitPrice}/un</span>
                            </div>
                            {itemOP?.photoUrl && (
                              <div className="mt-2 flex items-center gap-2">
                                <img 
                                  src={itemOP.photoUrl} 
                                  alt="Foto do item pronto" 
                                  className="w-10 h-10 rounded-lg object-cover border border-slate-200"
                                  referrerPolicy="no-referrer"
                                />
                                <span className="text-[10px] font-bold text-green-600 uppercase">Foto capturada</span>
                              </div>
                            )}
                          </div>
                        </div>
                        
                        <div className="flex items-center gap-3">
                          {itemOP && itemOP.status !== 'Entregue' && itemOP.status !== 'Finalizado' ? (
                            <button 
                              onClick={() => onAdvanceOP(itemOP)}
                              className="flex items-center gap-2 px-6 py-3 rounded-2xl text-xs font-black uppercase tracking-widest transition-all shadow-lg hover:scale-105 active:scale-95 bg-blue-600 text-white shadow-blue-200"
                            >
                              <Camera size={18} /> Dar Baixa
                            </button>
                          ) : (itemOP?.status === 'Finalizado' || itemOP?.status === 'Entregue') ? (
                            <div className={`flex items-center gap-2 px-6 py-3 rounded-2xl text-xs font-black uppercase tracking-widest border-2 ${
                              itemOP.status === 'Entregue' ? 'bg-emerald-100 text-emerald-600 border-emerald-200' : 'bg-green-50 text-green-600 border-green-100'
                            }`}>
                              <CheckCircle2 size={18} /> {itemOP.status === 'Entregue' ? 'Entregue' : 'Finalizado'}
                            </div>
                          ) : (
                            <div className="px-6 py-3 bg-slate-200 text-slate-500 rounded-2xl text-xs font-black uppercase">
                              Aguardando
                            </div>
                          )}

                          {itemOP && (
                            <button 
                              onClick={() => setViewingOP(itemOP)}
                              className="p-3 bg-white text-slate-400 hover:text-blue-600 rounded-2xl border border-slate-200 transition-all shadow-sm"
                              title="Visualizar OP"
                            >
                              <Eye size={20} />
                            </button>
                          )}
                        </div>
                      </div>
                    );
                  })}
                </div>

                <div className="pt-6 border-t border-slate-100 flex flex-wrap items-center justify-between gap-4">
                  <div className="flex gap-6">
                    <div>
                      <p className="text-[10px] font-black text-slate-400 uppercase">Total</p>
                      <p className="text-xl font-black text-slate-900">R$ {selectedOrder.totalValue.toLocaleString('pt-BR')}</p>
                    </div>
                    <div>
                      <p className="text-[10px] font-black text-slate-400 uppercase">Peso</p>
                      <p className="text-xl font-black text-slate-900">{(selectedOrder.totalWeight || 0).toFixed(2)} kg</p>
                    </div>
                  </div>
                  
                  <div className="flex flex-wrap gap-2">
                    <button 
                      onClick={() => handleDuplicateOrder(selectedOrder)}
                      className="flex items-center gap-2 bg-indigo-50 text-indigo-600 px-5 py-2.5 rounded-xl text-sm font-bold hover:bg-indigo-100 transition-all"
                    >
                      <Plus size={18} /> Duplicar
                    </button>
                    <button 
                      onClick={() => handleDeliver(selectedOrder.id)}
                      className="flex items-center gap-2 bg-emerald-600 text-white px-5 py-2.5 rounded-xl text-sm font-bold hover:bg-emerald-700 transition-all shadow-lg shadow-emerald-100"
                    >
                      <Truck size={18} /> Entregar
                    </button>
                    <button 
                      onClick={() => downloadOPs(selectedOrder.id)}
                      className="flex items-center gap-2 bg-slate-900 text-white px-5 py-2.5 rounded-xl text-sm font-bold hover:bg-slate-800 transition-all"
                    >
                      <FileDown size={18} /> OPs
                    </button>
                    <button 
                      onClick={() => setOrderToDelete(selectedOrder.id)}
                      className="flex items-center gap-2 bg-red-50 text-red-600 px-5 py-2.5 rounded-xl text-sm font-bold hover:bg-red-100 transition-all"
                    >
                      <Trash2 size={18} /> Excluir
                    </button>
                  </div>
                </div>
              </div>
            </motion.div>
          </div>
        )}
      </AnimatePresence>

      {/* Modal Novo Pedido */}
      <AnimatePresence>
        {orderToDelete && (
          <div key="order-delete-confirm-overlay" className="fixed inset-0 bg-slate-900/60 backdrop-blur-sm flex items-center justify-center p-4 z-[60]">
            <motion.div 
              initial={{ scale: 0.9, opacity: 0 }}
              animate={{ scale: 1, opacity: 1 }}
              exit={{ scale: 0.9, opacity: 0 }}
              className="bg-white rounded-3xl p-8 w-full max-w-sm shadow-2xl"
            >
              <h3 className="text-xl font-bold text-slate-900 mb-2">Confirmar Exclusão</h3>
              <p className="text-sm text-slate-500 mb-6">Tem certeza que deseja excluir o pedido <strong>#{orderToDelete}</strong>? Esta ação não pode ser desfeita.</p>
              
              <div className="grid grid-cols-2 gap-3">
                <button 
                  onClick={() => setOrderToDelete(null)}
                  className="p-4 rounded-2xl font-bold text-slate-400 hover:bg-slate-50 transition-all"
                >
                  Cancelar
                </button>
                <button 
                  onClick={() => handleDeleteOrder(orderToDelete)}
                  className="p-4 rounded-2xl font-bold bg-red-600 text-white hover:bg-red-700 transition-all shadow-lg shadow-red-100"
                >
                  Excluir
                </button>
              </div>
            </motion.div>
          </div>
        )}

        {showAdd && (
          <div className="fixed inset-0 bg-slate-900/60 backdrop-blur-sm flex items-center justify-center p-4 z-50 overflow-y-auto" onClick={() => setShowAdd(false)}>
            <motion.div 
              initial={{ scale: 0.9, opacity: 0 }} 
              animate={{ scale: 1, opacity: 1 }} 
              exit={{ scale: 0.9, opacity: 0 }} 
              className="bg-white rounded-3xl p-6 md:p-10 w-[95%] max-w-5xl shadow-2xl my-8 relative max-h-[90vh] overflow-y-auto"
              onClick={e => e.stopPropagation()}
            >
              <div className="flex justify-between items-center mb-10">
                <div>
                  <h3 className="text-3xl font-black text-slate-800">Lançar Novo Pedido</h3>
                  <p className="text-slate-400 font-medium">Preencha os dados do cliente e adicione os itens.</p>
                </div>
                <button onClick={() => setShowAdd(false)} className="p-3 hover:bg-slate-100 rounded-full transition-colors">
                  <X size={32} className="text-slate-400" />
                </button>
              </div>
              
              <div className="grid grid-cols-1 lg:grid-cols-3 gap-8">
                <div className="lg:col-span-1 space-y-6">
                  <div className="relative">
                    <div className="flex justify-between items-center mb-2">
                      <label className="block text-xs font-bold text-slate-400 uppercase tracking-wider">Cliente</label>
                      <button 
                        onClick={() => setShowAddClient(true)}
                        className="text-[10px] bg-blue-100 text-blue-600 px-2 py-1 rounded-lg font-bold hover:bg-blue-200 transition-all"
                      >
                        + Novo Cliente
                      </button>
                    </div>
                    <div className="relative">
                      <Search className="absolute left-4 top-1/2 -translate-y-1/2 text-slate-400" size={18} />
                      <input 
                        type="text"
                        placeholder="Pesquisar cliente..."
                        className="w-full pl-11 p-4 bg-slate-50 border border-slate-200 rounded-2xl outline-none focus:ring-2 focus:ring-blue-500"
                        value={clientSearch}
                        onChange={e => {
                          setClientSearch(e.target.value);
                          setShowClientResults(true);
                        }}
                        onFocus={() => setShowClientResults(true)}
                      />
                      {showClientResults && clientSearch && (
                        <div className="absolute z-10 w-full mt-2 bg-white border border-slate-200 rounded-2xl shadow-xl max-h-60 overflow-y-auto">
                          {clients.filter(c => c.name.toLowerCase().includes(clientSearch.toLowerCase())).map(c => (
                            <div 
                              key={`res-cli-${c.id}`}
                              className="p-4 hover:bg-blue-50 cursor-pointer border-b border-slate-50 last:border-0"
                              onClick={() => {
                                setNewOrder({...newOrder, clientId: c.id});
                                setClientSearch(c.name);
                                setShowClientResults(false);
                              }}
                            >
                              <p className="font-bold text-slate-800">{c.name}</p>
                              <p className="text-xs text-slate-400">{c.cnpj}</p>
                            </div>
                          ))}
                        </div>
                      )}
                    </div>
                  </div>

                  <div className="p-6 bg-blue-50 rounded-3xl border border-blue-100 relative">
                    <div className="flex justify-between items-center mb-4">
                      <h5 className="font-bold text-blue-900">Adicionar Item</h5>
                      <button 
                        onClick={() => setShowAddProduct(true)}
                        className="text-[10px] bg-blue-600 text-white px-2 py-1 rounded-lg font-bold hover:bg-blue-700 transition-all"
                      >
                        + Novo Produto
                      </button>
                    </div>
                    <div className="space-y-4">
                      <div className="relative">
                        <Search className="absolute left-3 top-1/2 -translate-y-1/2 text-blue-400" size={16} />
                        <input 
                          type="text"
                          placeholder="Pesquisar produto..."
                          className="w-full pl-10 p-3 bg-white border border-blue-200 rounded-xl text-sm outline-none focus:ring-2 focus:ring-blue-500"
                          value={productSearch}
                          onChange={e => {
                            setProductSearch(e.target.value);
                            setShowProductResults(true);
                          }}
                          onFocus={() => setShowProductResults(true)}
                        />
                        {showProductResults && productSearch && (
                          <div className="absolute z-10 w-full mt-2 bg-white border border-blue-200 rounded-xl shadow-xl max-h-48 overflow-y-auto">
                            {products.filter(p => p.name.toLowerCase().includes(productSearch.toLowerCase()) || p.id.toLowerCase().includes(productSearch.toLowerCase())).map(p => (
                              <div 
                                key={`res-prd-${p.id}`}
                                className="p-3 hover:bg-blue-50 cursor-pointer border-b border-blue-50 last:border-0"
                                onClick={() => {
                                  setNewItem({...newItem, productId: p.id, unitPrice: 0}); // Preço pode ser carregado se existir no produto
                                  setProductSearch(`${p.id} - ${p.name}`);
                                  setShowProductResults(false);
                                }}
                              >
                                <p className="font-bold text-slate-800 text-sm">{p.id} - {p.name}</p>
                                <p className="text-[10px] text-slate-400">{p.type} | {p.width}x{p.height}x{p.micra}</p>
                              </div>
                            ))}
                          </div>
                        )}
                      </div>
                      <div className="grid grid-cols-2 gap-3">
                        <div>
                          <label className="block text-[10px] font-bold text-blue-400 uppercase mb-1 ml-1">Qtd</label>
                          <input type="number" placeholder="0" className="w-full p-3 bg-white border border-blue-200 rounded-xl text-sm" value={newItem.quantity || ''} onChange={e => setNewItem({...newItem, quantity: Number(e.target.value)})} />
                        </div>
                        <div>
                          <label className="block text-[10px] font-bold text-blue-400 uppercase mb-1 ml-1">Preço Unit.</label>
                          <input type="number" placeholder="0.00" className="w-full p-3 bg-white border border-blue-200 rounded-xl text-sm" value={newItem.unitPrice || ''} onChange={e => setNewItem({...newItem, unitPrice: Number(e.target.value)})} />
                        </div>
                      </div>
                      <button 
                        onClick={handleAddItem} 
                        disabled={!newItem.productId || !newItem.quantity}
                        className="w-full bg-blue-600 text-white p-3 rounded-xl font-bold text-sm hover:bg-blue-700 transition-all disabled:opacity-50 disabled:cursor-not-allowed"
                      >
                        Adicionar ao Carrinho
                      </button>
                    </div>
                  </div>
                </div>

                <div className="lg:col-span-2">
                  <label className="block text-xs font-bold text-slate-400 uppercase mb-2 tracking-wider">Itens do Pedido</label>
                  <div className="bg-slate-50 rounded-3xl p-6 min-h-[300px] border border-slate-100">
                    {newOrder.items.length === 0 ? (
                      <div className="h-full flex flex-col items-center justify-center text-slate-400 space-y-2">
                        <ShoppingCart size={48} strokeWidth={1} />
                        <p className="text-sm italic">Nenhum item adicionado ainda.</p>
                      </div>
                    ) : (
                      <div className="space-y-3">
                        {newOrder.items.map((item, idx) => (
                          <div key={idx} className="bg-white p-4 rounded-2xl shadow-sm border border-slate-100">
                            {editingItemIdx === idx && tempEditItem ? (
                              <div className="space-y-3">
                                <div>
                                  <label className="block text-[10px] font-bold text-slate-400 uppercase mb-1">Nome do Produto</label>
                                  <input 
                                    type="text" 
                                    className="w-full p-2 bg-slate-50 border border-slate-200 rounded-lg text-sm font-bold text-blue-600"
                                    value={tempEditItem.productName}
                                    onChange={e => setTempEditItem({...tempEditItem, productName: e.target.value})}
                                  />
                                </div>
                                <div className="grid grid-cols-2 gap-3">
                                  <div>
                                    <label className="block text-[10px] font-bold text-slate-400 uppercase mb-1">Quantidade</label>
                                    <input 
                                      type="number" 
                                      className="w-full p-2 bg-slate-50 border border-slate-200 rounded-lg text-sm"
                                      value={tempEditItem.quantity}
                                      onChange={e => setTempEditItem({...tempEditItem, quantity: Number(e.target.value)})}
                                    />
                                  </div>
                                  <div>
                                    <label className="block text-[10px] font-bold text-slate-400 uppercase mb-1">Preço Unitário</label>
                                    <input 
                                      type="number" 
                                      step="0.01"
                                      className="w-full p-2 bg-slate-50 border border-slate-200 rounded-lg text-sm"
                                      value={tempEditItem.unitPrice}
                                      onChange={e => setTempEditItem({...tempEditItem, unitPrice: Number(e.target.value)})}
                                    />
                                  </div>
                                </div>
                                <div className="flex gap-2 justify-end pt-2">
                                  <button onClick={() => { setEditingItemIdx(null); setTempEditItem(null); }} className="px-3 py-1 text-xs font-bold text-slate-400 hover:bg-slate-50 rounded-lg">Cancelar</button>
                                  <button onClick={handleSaveEditItem} className="px-3 py-1 text-xs font-bold bg-blue-600 text-white rounded-lg hover:bg-blue-700">Salvar Alteração</button>
                                </div>
                              </div>
                            ) : (
                              <div className="flex justify-between items-center">
                                <div>
                                  <p className="font-bold text-slate-800">{item.productName}</p>
                                  <p className="text-xs text-slate-500">{item.quantity} un • {item.calculatedWeight}kg • R$ {item.unitPrice.toLocaleString('pt-BR', { minimumFractionDigits: 2 })}/un</p>
                                </div>
                                <div className="flex gap-1">
                                  <button onClick={() => handleStartEditItem(idx, item)} className="text-blue-400 hover:text-blue-600 p-2" title="Editar item">
                                    <Edit size={18} />
                                  </button>
                                  <button onClick={() => setNewOrder(prev => ({...prev, items: prev.items.filter((_, i) => i !== idx)}))} className="text-red-400 hover:text-red-600 p-2" title="Remover item">
                                    <Trash2 size={18} />
                                  </button>
                                </div>
                              </div>
                            )}
                          </div>
                        ))}
                          <div className="pt-6 border-t border-slate-200 mt-6 flex justify-between items-center">
                            <div>
                              <p className="text-xs font-bold text-slate-400 uppercase">Total Estimado</p>
                              <p className="text-3xl font-black text-slate-900">R$ {newOrder.items.reduce((acc, i) => acc + (i.quantity * i.unitPrice), 0).toLocaleString('pt-BR')}</p>
                            </div>
                            <div className="flex gap-3">
                              <button 
                                onClick={() => setShowAdd(false)}
                                className="px-8 py-4 bg-slate-100 text-slate-600 rounded-2xl font-bold hover:bg-slate-200 transition-all"
                              >
                                Cancelar
                              </button>
                              <button 
                                onClick={handleAddOrder} 
                                disabled={newOrder.items.length === 0 || !newOrder.clientId}
                                className="bg-green-600 text-white px-8 py-4 rounded-2xl font-bold hover:bg-green-700 transition-all shadow-lg shadow-green-100 disabled:opacity-50"
                              >
                                Fechar Pedido e Gerar OPs
                              </button>
                            </div>
                          </div>
                      </div>
                    )}
                  </div>
                </div>
              </div>
            </motion.div>
          </div>
        )}
      </AnimatePresence>

      {/* Modal Novo Cliente */}
      <AnimatePresence>
        {showAddClient && (
          <div className="fixed inset-0 bg-slate-900/60 backdrop-blur-sm flex items-center justify-center p-4 z-[70]" onClick={() => setShowAddClient(false)}>
            <motion.div 
              initial={{ scale: 0.9, opacity: 0 }} 
              animate={{ scale: 1, opacity: 1 }} 
              exit={{ scale: 0.9, opacity: 0 }} 
              className="bg-white rounded-3xl p-6 md:p-8 w-[95%] max-w-md shadow-2xl max-h-[90vh] overflow-y-auto relative"
              onClick={e => e.stopPropagation()}
            >
              <div className="flex justify-between items-center mb-8">
                <h3 className="text-2xl font-bold text-slate-800">Cadastrar Cliente</h3>
                <button onClick={() => setShowAddClient(false)} className="p-2 hover:bg-slate-100 rounded-full transition-colors">
                  <X size={24} className="text-slate-400" />
                </button>
              </div>
              <form onSubmit={handleAddClient} className="space-y-4">
                <div className="grid grid-cols-1 md:grid-cols-2 gap-4">
                  <input placeholder="Razão Social / Nome" className="w-full p-3 bg-slate-50 border border-slate-200 rounded-xl" value={newClient.name} onChange={e => setNewClient({...newClient, name: e.target.value})} required />
                  <input placeholder="Nome Fantasia" className="w-full p-3 bg-slate-50 border border-slate-200 rounded-xl" value={newClient.fantasyName} onChange={e => setNewClient({...newClient, fantasyName: e.target.value})} />
                </div>
                <div className="grid grid-cols-1 md:grid-cols-2 gap-4">
                  <input placeholder="CNPJ" className="w-full p-3 bg-slate-50 border border-slate-200 rounded-xl" value={newClient.cnpj} onChange={e => setNewClient({...newClient, cnpj: e.target.value})} required />
                  <input placeholder="E-mail" className="w-full p-3 bg-slate-50 border border-slate-200 rounded-xl" value={newClient.email} onChange={e => setNewClient({...newClient, email: e.target.value})} />
                </div>
                <input placeholder="Endereço" className="w-full p-3 bg-slate-50 border border-slate-200 rounded-xl" value={newClient.address} onChange={e => setNewClient({...newClient, address: e.target.value})} required />
                <div className="grid grid-cols-1 md:grid-cols-3 gap-4">
                  <input placeholder="CEP" className="w-full p-3 bg-slate-50 border border-slate-200 rounded-xl" value={newClient.cep} onChange={e => setNewClient({...newClient, cep: e.target.value})} />
                  <input placeholder="Cidade/UF" className="w-full p-3 bg-slate-50 border border-slate-200 rounded-xl" value={newClient.city} onChange={e => setNewClient({...newClient, city: e.target.value})} />
                  <input placeholder="Telefone" className="w-full p-3 bg-slate-50 border border-slate-200 rounded-xl" value={newClient.phone} onChange={e => setNewClient({...newClient, phone: e.target.value})} required />
                </div>
                <button type="submit" className="w-full bg-blue-600 text-white p-4 rounded-xl font-bold hover:bg-blue-700 transition-all shadow-lg shadow-blue-100 mt-4">
                  Salvar Cliente
                </button>
              </form>
            </motion.div>
          </div>
        )}
      </AnimatePresence>

      {/* Modal Novo Produto */}
      <AnimatePresence>
        {showAddProduct && (
          <div className="fixed inset-0 bg-slate-900/60 backdrop-blur-sm flex items-center justify-center p-4 z-[60]" onClick={() => setShowAddProduct(false)}>
            <motion.div 
              initial={{ scale: 0.9, opacity: 0 }} 
              animate={{ scale: 1, opacity: 1 }} 
              exit={{ scale: 0.9, opacity: 0 }} 
              className="bg-white rounded-3xl p-6 md:p-8 w-[95%] max-w-lg shadow-2xl max-h-[90vh] overflow-y-auto relative"
              onClick={e => e.stopPropagation()}
            >
              <div className="flex justify-between items-center mb-8">
                <h3 className="text-2xl font-bold text-slate-800">Cadastrar Produto</h3>
                <button onClick={() => setShowAddProduct(false)} className="p-2 hover:bg-slate-100 rounded-full transition-colors">
                  <X size={24} className="text-slate-400" />
                </button>
              </div>
              <form onSubmit={handleAddProduct} className="space-y-4">
                <div className="grid grid-cols-1 gap-4">
                  <input placeholder="Nome do Produto" className="w-full p-3 bg-slate-50 border border-slate-200 rounded-xl" value={newProduct.name} onChange={e => setNewProduct({...newProduct, name: e.target.value})} required />
                </div>
                <select className="w-full p-3 bg-slate-50 border border-slate-200 rounded-xl" value={newProduct.type} onChange={e => setNewProduct({...newProduct, type: e.target.value as any})}>
                  <option>Sacola</option>
                  <option>Saco</option>
                  <option>Envelope</option>
                  <option>Bobina</option>
                </select>
                <div className="grid grid-cols-3 gap-3">
                  <input type="number" placeholder="Larg (cm)" className="p-3 bg-slate-50 border border-slate-200 rounded-xl" value={newProduct.width || ''} onChange={e => setNewProduct({...newProduct, width: Number(e.target.value)})} />
                  <input type="number" placeholder="Alt (cm)" className="p-3 bg-slate-50 border border-slate-200 rounded-xl" value={newProduct.height || ''} onChange={e => setNewProduct({...newProduct, height: Number(e.target.value)})} />
                  <input type="number" placeholder="Micra" className="p-3 bg-slate-50 border border-slate-200 rounded-xl" value={newProduct.micra || ''} onChange={e => setNewProduct({...newProduct, micra: Number(e.target.value)})} />
                </div>
                <div className="grid grid-cols-2 gap-4">
                  <select className="w-full p-3 bg-slate-50 border border-slate-200 rounded-xl" value={newProduct.color} onChange={e => setNewProduct({...newProduct, color: e.target.value})}>
                    <option value="">Selecione a Cor</option>
                    <option value="Branco">Branco</option>
                    <option value="Preto">Preto</option>
                    <option value="Tiffany">Tiffany</option>
                    <option value="Rosa BB">Rosa BB</option>
                    <option value="Rosa Escuro">Rosa Escuro</option>
                    <option value="Pink Neon">Pink Neon</option>
                    <option value="Prata">Prata</option>
                    <option value="Vermelho">Vermelho</option>
                    <option value="Amarelo">Amarelo</option>
                    <option value="Lilas">Lilas</option>
                    <option value="Transparente">Transparente</option>
                    <option value="Azul">Azul</option>
                    <option value="Verde">Verde</option>
                    <option value="Laranja">Laranja</option>
                  </select>
                  <input type="number" step="0.001" placeholder="Peso (kg/milheiro)" className="w-full p-3 bg-slate-50 border border-slate-200 rounded-xl" value={newProduct.weightPerThousand || ''} onChange={e => setNewProduct({...newProduct, weightPerThousand: Number(e.target.value)})} />
                </div>
                
                <div className="grid grid-cols-2 gap-4">
                  <input placeholder="Extrusão (ex: 40)" className="w-full p-3 bg-slate-50 border border-slate-200 rounded-xl" value={newProduct.extrusion} onChange={e => setNewProduct({...newProduct, extrusion: e.target.value})} />
                  <input placeholder="Corte (ex: Lateral)" className="w-full p-3 bg-slate-50 border border-slate-200 rounded-xl" value={newProduct.cutting} onChange={e => setNewProduct({...newProduct, cutting: e.target.value})} />
                </div>
                
                <div className="p-4 bg-slate-50 rounded-2xl border border-slate-200">
                  <p className="text-xs font-bold text-slate-400 uppercase mb-3">Composição de Materiais e Pigmentos (%)</p>
                  <div className="space-y-2">
                    {stock.filter(s => s.category === 'Matéria Prima' || s.category === 'Pigmento').map(s => (
                      <div key={s.id} className="flex items-center justify-between gap-4">
                        <span className="text-sm text-slate-600 flex-1">{s.name} <span className="text-[10px] text-slate-400 uppercase">({s.category})</span></span>
                        <input 
                          type="number" 
                          placeholder="%" 
                          className="w-20 p-2 bg-white border border-slate-200 rounded-lg text-sm"
                          value={newProduct.materialMix.find(m => m.materialId === s.id)?.percentage || ''}
                          onChange={e => {
                            const val = Number(e.target.value);
                            const existing = newProduct.materialMix.filter(m => m.materialId !== s.id);
                            if (val > 0) {
                              setNewProduct({...newProduct, materialMix: [...existing, { materialId: s.id, percentage: val }]});
                            } else {
                              setNewProduct({...newProduct, materialMix: existing});
                            }
                          }}
                        />
                      </div>
                    ))}
                  </div>
                </div>

                <button type="submit" className="w-full bg-blue-600 text-white p-4 rounded-xl font-bold">Salvar no Catálogo</button>
              </form>
            </motion.div>
          </div>
        )}
      </AnimatePresence>

      {/* Modal Visualização de OP */}
      <AnimatePresence>
        {viewingOP && (
          <div className="fixed inset-0 bg-slate-900/80 backdrop-blur-md flex flex-col items-center justify-end sm:justify-center p-0 sm:p-4 z-[9999]" onClick={() => setViewingOP(null)}>
            <motion.div 
              initial={{ y: "100%", opacity: 0 }} 
              animate={{ y: 0, opacity: 1 }} 
              exit={{ y: "100%", opacity: 0 }} 
              transition={{ type: "spring", damping: 25, stiffness: 200 }}
              className="bg-white rounded-t-3xl sm:rounded-3xl w-full max-w-5xl shadow-2xl relative overflow-hidden flex flex-col max-h-[95vh] sm:max-h-[90vh]"
              onClick={e => e.stopPropagation()}
            >
              {/* Handle visual para mobile */}
              <div className="sm:hidden w-full flex justify-center pt-3 pb-1 bg-slate-100">
                <div className="w-12 h-1.5 bg-slate-300 rounded-full"></div>
              </div>

              <div className="p-4 bg-slate-100 border-b border-slate-200 flex flex-wrap gap-3 justify-between items-center sticky top-0 z-10">
                <div className="flex items-center gap-3">
                  <div className="bg-blue-600 p-2 rounded-lg text-white">
                    <FileText size={20} />
                  </div>
                  <div>
                    <h3 className="font-black text-slate-800 uppercase tracking-tighter text-sm sm:text-base">Ordem de Produção</h3>
                    <p className="text-[10px] text-slate-500 font-bold uppercase">{viewingOP.id} • {viewingOP.client}</p>
                  </div>
                </div>
                
                <div className="flex items-center gap-2 ml-auto">
                  <button 
                    onClick={() => {
                      // Tentar imprimir a área específica ou baixar o PDF
                      downloadOPs(viewingOP.orderId);
                    }}
                    className="flex items-center gap-2 bg-blue-600 text-white px-3 sm:px-5 py-2 sm:py-2.5 rounded-xl font-bold text-xs sm:text-sm hover:bg-blue-700 transition-all shadow-lg shadow-blue-200"
                  >
                    <Printer size={18} /> <span className="hidden xs:inline">Imprimir / Baixar</span>
                  </button>
                  <button 
                    onClick={() => setViewingOP(null)} 
                    className="flex items-center gap-2 bg-white border-2 border-slate-200 text-slate-600 px-3 sm:px-5 py-2 sm:py-2.5 rounded-xl font-bold text-xs sm:text-sm hover:bg-slate-50 transition-all"
                  >
                    <X size={20} /> <span className="hidden xs:inline">Fechar</span>
                  </button>
                </div>
              </div>

              <div className="flex-1 overflow-y-auto p-4 sm:p-10 bg-slate-50/50">
                <div className="bg-white shadow-xl border border-slate-200 mx-auto max-w-[800px] p-4 sm:p-8 font-mono text-[9px] sm:text-[10px] text-slate-900 leading-tight print:shadow-none print:border-none">
                  {/* Header Style Excel */}
                  <div className="border-2 border-slate-900">
                    <div className="flex border-b-2 border-slate-900 h-16">
                      <div className="w-1/4 border-r-2 border-slate-900 flex items-center justify-center font-black text-lg">SOUPLASTIC</div>
                      <div className="w-1/2 border-r-2 border-slate-900 flex items-center justify-center font-black text-base sm:text-xl text-center">ORDEM DE PRODUÇÃO (OP)</div>
                      <div className="w-1/4 flex flex-col">
                        <div className="h-1/2 border-b-2 border-slate-900 flex items-center px-2 font-bold">Data: {new Date(viewingOP.createdAt).toLocaleDateString('pt-BR')}</div>
                        <div className="h-1/2 flex items-center px-2 font-bold bg-slate-100 text-blue-600">OP: {viewingOP.id}</div>
                      </div>
                    </div>

                    <div className="flex border-b-2 border-slate-900 h-10">
                      <div className="w-2/3 border-r-2 border-slate-900 flex items-center px-2 overflow-hidden whitespace-nowrap text-ellipsis">
                        <span className="font-bold mr-2">CLIENTE:</span> {viewingOP.client}
                      </div>
                      <div className="w-1/3 flex items-center px-2">
                        <span className="font-bold mr-2">PEDIDO:</span> #{viewingOP.orderId}
                      </div>
                    </div>

                    <div className="flex border-b-2 border-slate-900 h-10">
                      <div className="w-1/3 border-r-2 border-slate-900 flex items-center px-2">
                        <span className="font-bold mr-2">SOLICITANTE:</span> VERONICA
                      </div>
                      <div className="w-1/3 border-r-2 border-slate-900 flex items-center px-2">
                        <span className="font-bold mr-2">ASSI:</span> ________________
                      </div>
                      <div className="w-1/3 flex items-center px-2">
                        <span className="font-bold mr-2">PREVISÃO:</span> ___/___/___
                      </div>
                    </div>

                    {/* Layout / Impressão Section */}
                    <div className="flex border-b-2 border-slate-900 h-8 bg-slate-100 font-bold">
                      <div className="w-1/3 border-r-2 border-slate-900 flex items-center justify-center">LAYOUT</div>
                      <div className="w-1/3 border-r-2 border-slate-900 flex items-center justify-center">IMPRESSÃO</div>
                      <div className="w-1/3 flex items-center justify-center">APROVADO C/ RELEITURA</div>
                    </div>
                    <div className="flex border-b-2 border-slate-900 h-12">
                      <div className="w-1/3 border-r-2 border-slate-900 flex items-center justify-center">
                        <div className="flex gap-4">
                          <div className="flex items-center gap-1"><div className="w-4 h-4 border border-slate-900"></div> OK</div>
                          <div className="flex items-center gap-1"><div className="w-4 h-4 border border-slate-900"></div> NÃO</div>
                        </div>
                      </div>
                      <div className="w-1/3 border-r-2 border-slate-900 flex items-center justify-center">
                        <div className="flex gap-4">
                          <div className="flex items-center gap-1"><div className="w-4 h-4 border border-slate-900"></div> OK</div>
                          <div className="flex items-center gap-1"><div className="w-4 h-4 border border-slate-900"></div> NÃO</div>
                        </div>
                      </div>
                      <div className="w-1/3 flex items-center justify-center">
                        <div className="flex gap-4">
                          <div className="flex items-center gap-1"><span className="font-bold">APROVADO</span> <div className="w-4 h-4 border border-slate-900"></div></div>
                          <div className="flex items-center gap-1"><span className="font-bold">NEGADO</span> <div className="w-4 h-4 border border-slate-900"></div></div>
                        </div>
                      </div>
                    </div>

                    {/* Bobinas Table */}
                    <div className="bg-slate-200 text-center font-bold py-1 border-b-2 border-slate-900 uppercase tracking-widest">Observações do Pedido</div>
                    <div className="grid grid-cols-7 border-b-2 border-slate-900 font-bold bg-slate-50">
                      <div className="border-r border-slate-900 px-1 py-1">BOBINA</div>
                      <div className="border-r border-slate-900 px-1 py-1">KG</div>
                      <div className="border-r border-slate-900 px-1 py-1">EXTRUSOR</div>
                      <div className="border-r border-slate-900 px-1 py-1">BOBINA</div>
                      <div className="border-r border-slate-900 px-1 py-1">KG</div>
                      <div className="border-r border-slate-900 px-1 py-1">EXTRUSOR</div>
                      <div className="px-1 py-1">OBSERVAÇÃO</div>
                    </div>
                    {[1, 2, 3, 4].map(i => (
                      <div key={i} className="grid grid-cols-7 border-b border-slate-400 h-6">
                        <div className="border-r border-slate-900 px-1 flex items-center font-bold">BOBINA 0{i}:</div>
                        <div className="border-r border-slate-900"></div>
                        <div className="border-r border-slate-900"></div>
                        <div className="border-r border-slate-900 px-1 flex items-center font-bold">BOBINA 0{i+4}:</div>
                        <div className="border-r border-slate-900"></div>
                        <div className="border-r border-slate-900"></div>
                        <div></div>
                      </div>
                    ))}

                    {/* Descrição do Pedido */}
                    <div className="bg-slate-200 text-center font-bold py-1 border-y-2 border-slate-900 uppercase tracking-widest">Descrição do Pedido</div>
                    <div className="p-4 space-y-4 text-[11px] sm:text-[12px]">
                      <div className="flex flex-wrap justify-between border-b border-slate-200 pb-2 gap-2">
                        <div><span className="font-bold">QUANTIDADE:</span> {viewingOP.quantity} {viewingOP.productType}</div>
                        <div><span className="font-bold">MATERIAL:</span> {viewingOP.materialMix?.map(m => {
                          const s = stock.find(item => item.id === m.materialId);
                          return `${s?.name} (${m.percentage}%)`;
                        }).join(', ') || 'HD'}</div>
                        <div><span className="font-bold">BIODEGRADÁVEL:</span> ( ) SIM ( ) NÃO</div>
                      </div>
                      <div className="flex flex-wrap justify-between border-b border-slate-200 pb-2 gap-2">
                        <div><span className="font-bold">MODELO:</span> {viewingOP.productName}</div>
                        <div><span className="font-bold">ESPESSURA:</span> {products.find(p => p.id === viewingOP.productId)?.micra}</div>
                        <div><span className="font-bold">COR DA SACOLA:</span> {products.find(p => p.id === viewingOP.productId)?.color}</div>
                      </div>
                      <div className="flex flex-wrap justify-between border-b border-slate-200 pb-2 gap-2">
                        <div><span className="font-bold">EXTRUSÃO:</span> {viewingOP.extrusion || '---'}</div>
                        <div><span className="font-bold">CORTE:</span> {viewingOP.cutting || '---'}</div>
                        <div><span className="font-bold">PESO ALVO:</span> {viewingOP.targetWeight} KG</div>
                      </div>
                    </div>

                    {/* Production Steps */}
                    {['Extrusão', 'Impressão', 'Corte e Solda', 'Empacotamento'].map(step => (
                      <div key={step} className="border-t-2 border-slate-900">
                        <div className="bg-slate-100 font-bold px-2 py-1 border-b border-slate-900 text-center uppercase">{step} - INFORMAR QUANTIDADE</div>
                        <div className="grid grid-cols-3 h-16">
                          <div className="border-r border-slate-900 p-1 flex flex-col justify-between">
                            <div>DATA INÍCIO: ___/___/___</div>
                            <div>DATA FIM: ___/___/___</div>
                          </div>
                          <div className="border-r border-slate-900 p-1 flex flex-col justify-between">
                            <div>OPERADOR: ________________</div>
                            <div>QUANTIDADE: _______________</div>
                          </div>
                          <div className="p-1">OBS:</div>
                        </div>
                      </div>
                    ))}
                  </div>
                  <div className="mt-4 text-[8px] italic">* Este documento deve ser devolvido ao escritório com todos os campos preenchidos.</div>
                </div>
              </div>
            </motion.div>
          </div>
        )}
      </AnimatePresence>
    </div>
  );
};

const Production = ({ ops, onAdvanceOP, onRefreshProduction, onAddOP }: { 
  ops: ProductionOP[], 
  onAdvanceOP: (op: ProductionOP) => void,
  onRefreshProduction: () => void,
  onAddOP: (data: any) => void
}) => {
  const [showAdd, setShowAdd] = useState(false);
  const [newOP, setNewOP] = useState({ client: '', productName: '', productType: 'Sacola', quantity: 0 });
  
  const handleCreateOP = async (e: React.FormEvent) => {
    e.preventDefault();
    await onAddOP(newOP);
    setShowAdd(false);
  };

  return (
    <div className="space-y-6">
      <div className="flex justify-between items-center">
        <div>
          <h2 className="text-2xl font-bold text-slate-900">Rastreamento de Produção</h2>
          <p className="text-slate-500 text-sm">Controle de OPs de ponta a ponta.</p>
        </div>
        <button 
          onClick={() => setShowAdd(true)}
          className="bg-indigo-600 hover:bg-indigo-700 text-white px-4 py-2 rounded-xl flex items-center gap-2 transition-colors shadow-lg shadow-indigo-200"
        >
          <Plus size={20} /> Abrir Nova OP
        </button>
      </div>

      <div className="grid grid-cols-1 gap-4">
        {(ops || []).map(op => (
          <div key={`op-view-${op.id}`} className={`p-6 rounded-2xl shadow-sm border flex items-center justify-between transition-all ${
            op.status === 'Finalizado' || op.status === 'Entregue' 
              ? 'bg-emerald-50/50 border-emerald-100' 
              : 'bg-white border-slate-100'
          }`}>
            <div>
              <div className="flex items-center gap-2 mb-1">
                <span className="text-xs font-bold text-slate-400 uppercase tracking-widest">{op.id}</span>
                <h4 className="font-bold text-slate-800">{op.client}</h4>
              </div>
              <div className="flex gap-4 text-sm text-slate-500">
                <span>{op.productType}</span>
                <span>{op.quantity} un</span>
                <span className={`px-2 py-0.5 rounded-full text-[10px] font-bold uppercase ${
                  op.status === 'Finalizado' || op.status === 'Entregue' ? 'bg-emerald-100 text-emerald-700' : 'bg-blue-100 text-blue-700'
                }`}>
                  {op.status}
                </span>
              </div>
            </div>
            
            {op.status !== 'Entregue' && op.status !== 'Finalizado' && (
              <button 
                onClick={() => onAdvanceOP(op)}
                className="bg-blue-600 hover:bg-blue-700 text-white px-4 py-2 rounded-xl font-bold text-sm transition-all shadow-lg shadow-blue-100 flex items-center gap-2"
              >
                <Camera size={16} /> Dar Baixa
              </button>
            )}
          </div>
        ))}
      </div>

      <AnimatePresence>
        {showAdd && (
          <div className="fixed inset-0 bg-black/50 backdrop-blur-sm flex items-center justify-center p-4 z-50">
            <motion.div initial={{ scale: 0.9, opacity: 0 }} animate={{ scale: 1, opacity: 1 }} exit={{ scale: 0.9, opacity: 0 }} className="bg-white rounded-3xl p-8 w-[95%] max-w-md max-h-[90vh] overflow-y-auto">
              <div className="flex justify-between items-center mb-6">
                <h3 className="text-xl font-bold">Abrir Nova OP</h3>
                <button onClick={() => setShowAdd(false)}><X /></button>
              </div>
              <form onSubmit={handleCreateOP} className="space-y-4">
                <input placeholder="Cliente" className="w-full p-3 bg-slate-50 border border-slate-200 rounded-xl" value={newOP.client} onChange={e => setNewOP({...newOP, client: e.target.value})} required />
                <select className="w-full p-3 bg-slate-50 border border-slate-200 rounded-xl" value={newOP.productType} onChange={e => setNewOP({...newOP, productType: e.target.value})}>
                  <option>Sacola</option>
                  <option>Bobina</option>
                </select>
                <input type="number" placeholder="Quantidade" className="w-full p-3 bg-slate-50 border border-slate-200 rounded-xl" value={newOP.quantity} onChange={e => setNewOP({...newOP, quantity: Number(e.target.value)})} required />
                <button type="submit" className="w-full bg-indigo-600 text-white p-4 rounded-xl font-bold">Iniciar Produção</button>
              </form>
            </motion.div>
          </div>
        )}
      </AnimatePresence>
    </div>
  );
};

const Finance = ({ finance, onAdd, onAddBulk, onUpdate, onDelete }: {
  finance: FinanceItem[],
  onAdd: (data: any) => Promise<any> | void,
  onAddBulk: (data: any[]) => Promise<any> | void,
  onUpdate: (id: string, data: any) => Promise<any> | void,
  onDelete: (id: string) => Promise<any> | void
}) => {
  const [showAdd, setShowAdd] = useState(false);
  const [isImporting, setIsImporting] = useState(false);
  const [newItem, setNewItem] = useState({ 
    description: '', 
    value: 0, 
    dueDate: '', 
    status: 'Pendente', 
    type: 'Pagar', 
    category: 'Outros',
    orderNumber: '',
    invoiceNumber: ''
  });
  
  // Filter states
  const [searchTerm, setSearchTerm] = useState('');
  const [filterType, setFilterType] = useState<'Todos' | 'Receber' | 'Pagar'>('Todos');
  const [filterStatus, setFilterStatus] = useState<'Todos' | 'Pago' | 'Pendente' | 'Atrasado'>('Todos');

  // Proof Modal state
  const [selectedItemForProof, setSelectedItemForProof] = useState<FinanceItem | null>(null);
  const [proofFile, setProofFile] = useState<string>('');
  const [viewingProof, setViewingProof] = useState<FinanceItem | null>(null);
  const [itemToDelete, setItemToDelete] = useState<string | null>(null);
  const [deletePassword, setDeletePassword] = useState('');
  const [deleteError, setDeleteError] = useState(false);

  const categories = ['Água', 'Energia', 'Funcionário', 'Matéria Prima', 'Venda', 'Outros'];

  const getStatus = (item: FinanceItem) => {
    if (item.status === 'Pago') return 'Pago';
    const today = new Date();
    today.setHours(0, 0, 0, 0);
    const dueDate = new Date(item.dueDate);
    return dueDate < today ? 'Atrasado' : 'Pendente';
  };

  const filteredFinance = finance
    .filter(item => {
      const status = getStatus(item);
      const matchesSearch = item.description.toLowerCase().includes(searchTerm.toLowerCase()) || 
                           (item.category || '').toLowerCase().includes(searchTerm.toLowerCase()) ||
                           (item.invoiceNumber || '').toLowerCase().includes(searchTerm.toLowerCase()) ||
                           (item.orderNumber || '').toLowerCase().includes(searchTerm.toLowerCase());
      const matchesType = filterType === 'Todos' || item.type === filterType;
      const matchesStatus = filterStatus === 'Todos' || status === filterStatus;
      return matchesSearch && matchesType && matchesStatus;
    })
    .sort((a, b) => {
      const statusA = getStatus(a);
      const statusB = getStatus(b);
      if (statusA === 'Atrasado' && statusB !== 'Atrasado') return -1;
      if (statusA !== 'Atrasado' && statusB === 'Atrasado') return 1;
      return new Date(a.dueDate).getTime() - new Date(b.dueDate).getTime();
    });

  const handleExcelImport = async (e: React.ChangeEvent<HTMLInputElement>) => {
    const file = e.target.files?.[0];
    if (!file) return;

    setIsImporting(true);
    const reader = new FileReader();
    
    reader.onload = async (evt) => {
      try {
        const bstr = evt.target?.result;
        const wb = XLSX.read(bstr, { type: 'binary' });
        const wsname = wb.SheetNames[0];
        const ws = wb.Sheets[wsname];
        const data = XLSX.utils.sheet_to_json(ws);

        const mappedData = data.map((row: any) => {
          let dueDate = '';
          if (row['Data']) {
            const parts = String(row['Data']).split('/');
            if (parts.length === 3) {
              dueDate = `${parts[2]}-${parts[1]}-${parts[0]}`;
            }
          }

          let value = 0;
          if (row['Valor']) {
            const valStr = String(row['Valor']).replace(/\./g, '').replace(',', '.');
            value = parseFloat(valStr) || 0;
          }

          return {
            orderNumber: String(row['Cód. Inter'] || row['Nº'] || ''),
            invoiceNumber: String(row['Nº boleto'] || row['NF-e'] || ''),
            description: `${row['Entidade'] || ''} - ${row['Descrição'] || ''}`.trim(),
            value,
            dueDate,
            status: (row['Situação'] === 'Confirmado' || row['Situação'] === 'Concretizada') ? 'Pago' : 'Pendente',
            type: 'Receber',
            category: row['Plano de c'] || 'Venda'
          };
        });

        await onAddBulk(mappedData);
        alert(`${mappedData.length} boletos importados com sucesso!`);
      } catch (error) {
        console.error('Erro ao importar Excel:', error);
        alert('Erro ao processar o arquivo Excel. Verifique o formato.');
      } finally {
        setIsImporting(false);
        e.target.value = '';
      }
    };

    reader.readAsBinaryString(file);
  };

  const handleAdd = async (e: React.FormEvent) => {
    e.preventDefault();
    const id = Date.now().toString();
    await onAdd({ ...newItem, id });
    setShowAdd(false);
    setNewItem({ 
      description: '', value: 0, dueDate: '', status: 'Pendente', type: 'Pagar', category: 'Outros',
      orderNumber: '', invoiceNumber: ''
    });
  };

  const handleMarkAsPaid = async () => {
    if (!selectedItemForProof || !proofFile) return;
    await onUpdate(selectedItemForProof.id.toString(), { 
      status: 'Pago',
      proofName: proofFile
    });
    setSelectedItemForProof(null);
    setProofFile('');
  };

  const confirmDelete = async () => {
    if (deletePassword !== 'SouPlastic@2024') {
      setDeleteError(true);
      return;
    }
    if (itemToDelete) {
      await onDelete(itemToDelete);
      setItemToDelete(null);
      setDeletePassword('');
      setDeleteError(false);
    }
  };

  const quickAdd = (category: string) => {
    setNewItem({
      ...newItem,
      category,
      description: `Conta de ${category} - ${new Date().toLocaleDateString('pt-BR', { month: 'long' })}`,
      type: 'Pagar'
    });
    setShowAdd(true);
  };

  return (
    <div className="space-y-6">
      <div className="flex flex-col md:flex-row justify-between items-start md:items-center gap-4">
        <div>
          <h2 className="text-2xl font-bold text-slate-900">Financeiro</h2>
          <p className="text-slate-500 text-sm">Controle de entradas e saídas da SouPlastic.</p>
        </div>
        <div className="flex flex-wrap gap-2">
          <button 
            onClick={() => setShowAdd(true)}
            className="bg-blue-600 hover:bg-blue-700 text-white px-4 py-2 rounded-xl flex items-center gap-2 transition-colors shadow-lg shadow-blue-200"
          >
            <Plus size={20} /> Novo Lançamento
          </button>
          <label className="bg-emerald-600 hover:bg-emerald-700 text-white px-4 py-2 rounded-xl flex items-center gap-2 transition-colors shadow-lg shadow-emerald-200 cursor-pointer">
            {isImporting ? <Loader2 className="animate-spin" size={20} /> : <FileUp size={20} />}
            {isImporting ? 'Importando...' : 'Importar Excel'}
            <input type="file" accept=".xlsx, .xls" className="hidden" onChange={handleExcelImport} disabled={isImporting} />
          </label>
        </div>
      </div>

      {/* Atalhos de Contas Básicas */}
      <div className="bg-white p-4 rounded-2xl border border-slate-100 shadow-sm">
        <p className="text-xs font-bold text-slate-400 uppercase mb-3 tracking-wider">Lançamentos Rápidos (Contas Básicas)</p>
        <div className="flex flex-wrap gap-2">
          {['Água', 'Energia', 'Funcionário', 'Matéria Prima'].map(cat => (
            <button 
              key={cat}
              onClick={() => quickAdd(cat)}
              className="px-4 py-2 bg-slate-50 hover:bg-blue-50 hover:text-blue-600 border border-slate-200 rounded-xl text-sm font-semibold transition-all flex items-center gap-2"
            >
              <Plus size={14} /> {cat}
            </button>
          ))}
        </div>
      </div>

      {/* Filtros e Pesquisa */}
      <div className="bg-white p-4 rounded-2xl border border-slate-100 shadow-sm flex flex-col md:flex-row gap-4">
        <div className="flex-1 relative">
          <Search className="absolute left-3 top-1/2 -translate-y-1/2 text-slate-400" size={18} />
          <input 
            type="text"
            placeholder="Pesquisar por descrição, categoria, NF-e ou Nº..."
            className="w-full pl-10 pr-4 py-2 bg-slate-50 border border-slate-200 rounded-xl outline-none focus:ring-2 focus:ring-blue-500"
            value={searchTerm}
            onChange={e => setSearchTerm(e.target.value)}
          />
        </div>
        <div className="flex gap-2">
          <select 
            className="bg-slate-50 border border-slate-200 rounded-xl px-3 py-2 outline-none focus:ring-2 focus:ring-blue-500 text-sm font-medium"
            value={filterType}
            onChange={e => setFilterType(e.target.value as any)}
          >
            <option value="Todos">Todos Tipos</option>
            <option value="Receber">Receber</option>
            <option value="Pagar">Pagar</option>
          </select>
          <select 
            className="bg-slate-50 border border-slate-200 rounded-xl px-3 py-2 outline-none focus:ring-2 focus:ring-blue-500 text-sm font-medium"
            value={filterStatus}
            onChange={e => setFilterStatus(e.target.value as any)}
          >
            <option value="Todos">Todos Status</option>
            <option value="Pendente">Pendente</option>
            <option value="Atrasado">Atrasado</option>
            <option value="Pago">Pago</option>
          </select>
        </div>
      </div>

      <div className="bg-white rounded-2xl border border-slate-100 shadow-sm overflow-hidden">
        <div className="overflow-x-auto">
          <table className="w-full text-left border-collapse">
            <thead>
              <tr className="bg-slate-50 border-b border-slate-100">
                <th className="p-4 text-xs font-bold text-slate-400 uppercase tracking-wider">Nº</th>
                <th className="p-4 text-xs font-bold text-slate-400 uppercase tracking-wider">Cliente</th>
                <th className="p-4 text-xs font-bold text-slate-400 uppercase tracking-wider">Data</th>
                <th className="p-4 text-xs font-bold text-slate-400 uppercase tracking-wider text-center">Situação</th>
                <th className="p-4 text-xs font-bold text-slate-400 uppercase tracking-wider text-right">Valor</th>
                <th className="p-4 text-xs font-bold text-slate-400 uppercase tracking-wider text-center">Ações</th>
              </tr>
            </thead>
            <tbody className="divide-y divide-slate-50">
              {filteredFinance.length === 0 ? (
                <tr>
                  <td colSpan={6} className="p-12 text-center">
                    <div className="bg-slate-50 w-16 h-16 rounded-full flex items-center justify-center mx-auto mb-4">
                      <Search size={32} className="text-slate-300" />
                    </div>
                    <p className="text-slate-500 font-medium">Nenhum boleto encontrado.</p>
                  </td>
                </tr>
              ) : (
                filteredFinance.map(item => {
                  const status = getStatus(item);
                  return (
                    <tr key={item.id} className={`hover:bg-slate-50/50 transition-colors ${status === 'Atrasado' ? 'bg-red-50/20' : ''}`}>
                      <td className="p-4 text-sm text-slate-500 font-mono">{item.orderNumber || '-'}</td>
                      <td className="p-4">
                        <p className="text-sm font-bold text-slate-800">{item.description}</p>
                        <p className="text-[10px] text-slate-400 italic">({item.category || 'Outros'})</p>
                      </td>
                      <td className="p-4 text-sm text-slate-600">{new Date(item.dueDate).toLocaleDateString('pt-BR')}</td>
                      <td className="p-4 text-center">
                        <button 
                          onClick={() => status === 'Pago' ? setViewingProof(item) : setSelectedItemForProof(item)}
                          className="hover:opacity-80 transition-opacity"
                        >
                          {status === 'Pago' ? (
                            <span className="inline-flex items-center gap-1 px-2 py-1 bg-green-500 text-white text-[10px] font-bold rounded uppercase">Concretizada</span>
                          ) : status === 'Atrasado' ? (
                            <span className="inline-flex items-center gap-1 px-2 py-1 bg-red-600 text-white text-[10px] font-bold rounded uppercase animate-pulse">Atrasado</span>
                          ) : (
                            <span className="inline-flex items-center gap-1 px-2 py-1 bg-slate-200 text-slate-600 text-[10px] font-bold rounded uppercase">Pendente</span>
                          )}
                        </button>
                      </td>
                      <td className={`p-4 text-sm font-black text-right ${item.type === 'Receber' ? 'text-green-600' : 'text-red-600'}`}>
                        {item.value.toLocaleString('pt-BR', { minimumFractionDigits: 2 })}
                      </td>
                      <td className="p-4">
                        <div className="flex items-center justify-center gap-1">
                          <button 
                            onClick={() => item.status === 'Pago' ? setViewingProof(item) : setSelectedItemForProof(item)}
                            className="p-1.5 bg-[#f39c12] text-white rounded hover:opacity-80 transition-all"
                            title="Ver Detalhes / Comprovante"
                          >
                            <FileDown size={14} />
                          </button>
                          <button 
                            onClick={() => setItemToDelete(item.id)}
                            className="p-1.5 bg-[#dd4b39] text-white rounded hover:opacity-80 transition-all"
                            title="Excluir"
                          >
                            <X size={14} />
                          </button>
                        </div>
                      </td>
                    </tr>
                  );
                })
              )}
            </tbody>
          </table>
        </div>
      </div>

      {/* Modal de Comprovante */}
      <AnimatePresence>
        {selectedItemForProof && (
          <div className="fixed inset-0 bg-black/50 backdrop-blur-sm flex items-center justify-center p-4 z-50">
            <motion.div 
              initial={{ scale: 0.9, opacity: 0 }}
              animate={{ scale: 1, opacity: 1 }}
              exit={{ scale: 0.9, opacity: 0 }}
              className="bg-white rounded-2xl p-8 w-[95%] max-w-md shadow-2xl max-h-[90vh] overflow-y-auto"
            >
              <div className="flex justify-between items-center mb-6">
                <h3 className="text-xl font-bold">Anexar Comprovante</h3>
                <button onClick={() => { setSelectedItemForProof(null); setProofFile(''); }} className="p-2 bg-slate-100 hover:bg-slate-200 rounded-full text-slate-600 transition-colors">
                  <X size={20} />
                </button>
              </div>
              
              <div className="bg-slate-50 p-4 rounded-xl mb-6 border border-slate-100">
                <p className="text-xs font-bold text-slate-400 uppercase mb-1">Item</p>
                <p className="font-bold text-slate-800">{selectedItemForProof.description}</p>
                <p className="text-sm font-bold text-blue-600 mt-1">R$ {selectedItemForProof.value.toLocaleString('pt-BR')}</p>
              </div>

              <div className="space-y-4">
                <div className="bg-slate-50 p-4 rounded-xl border border-slate-100 space-y-2 mb-4">
                  <div className="flex justify-between text-xs">
                    <span className="text-slate-500">Nº Pedido:</span>
                    <span className="font-bold text-slate-800">{selectedItemForProof.orderNumber || '-'}</span>
                  </div>
                  <div className="flex justify-between text-xs">
                    <span className="text-slate-500">Descrição:</span>
                    <span className="font-bold text-slate-800">{selectedItemForProof.description}</span>
                  </div>
                  <div className="flex justify-between text-xs">
                    <span className="text-slate-500">Valor:</span>
                    <span className="font-bold text-slate-900">R$ {selectedItemForProof.value.toLocaleString('pt-BR')}</span>
                  </div>
                </div>

                <p className="text-sm text-slate-600">Para marcar este boleto como **Pago**, você precisa anexar o comprovante de pagamento.</p>
                
                <label className="block">
                  <div className={`
                    border-2 border-dashed rounded-2xl p-8 text-center transition-all cursor-pointer
                    ${proofFile ? 'border-green-500 bg-green-50' : 'border-slate-200 hover:border-blue-500 hover:bg-blue-50'}
                  `}>
                    {proofFile ? (
                      <div className="flex flex-col items-center gap-2 text-green-600">
                        <CheckCircle2 size={32} />
                        <p className="font-bold text-sm">{proofFile}</p>
                        <button onClick={(e) => { e.preventDefault(); setProofFile(''); }} className="text-xs text-red-500 underline">Remover</button>
                      </div>
                    ) : (
                      <div className="flex flex-col items-center gap-2 text-slate-400">
                        <FileUp size={32} />
                        <p className="font-bold text-sm">Clique para selecionar o arquivo</p>
                        <p className="text-xs">PDF, JPG ou PNG</p>
                      </div>
                    )}
                    <input 
                      type="file" 
                      className="hidden" 
                      onChange={(e) => setProofFile(e.target.files?.[0]?.name || '')} 
                    />
                  </div>
                </label>

                <div className="grid grid-cols-2 gap-3 mt-6">
                  <button 
                    onClick={() => { setSelectedItemForProof(null); setProofFile(''); }}
                    className="w-full p-4 rounded-xl font-bold bg-slate-100 text-slate-600 hover:bg-slate-200 transition-all"
                  >
                    Fechar
                  </button>
                  <button 
                    disabled={!proofFile}
                    onClick={handleMarkAsPaid}
                    className={`
                      w-full p-4 rounded-xl font-bold transition-all flex items-center justify-center gap-2
                      ${proofFile ? 'bg-green-600 text-white hover:bg-green-700' : 'bg-slate-50 text-slate-300 cursor-not-allowed'}
                    `}
                  >
                    <CheckCircle2 size={20} /> Pagar
                  </button>
                </div>
              </div>
            </motion.div>
          </div>
        )}
      </AnimatePresence>

      {/* Modal de Visualização de Comprovante */}
      <AnimatePresence>
        {viewingProof && (
          <div className="fixed inset-0 bg-black/50 backdrop-blur-sm flex items-center justify-center p-4 z-50">
            <motion.div 
              initial={{ scale: 0.9, opacity: 0 }}
              animate={{ scale: 1, opacity: 1 }}
              exit={{ scale: 0.9, opacity: 0 }}
              className="bg-white rounded-2xl p-8 w-[95%] max-w-md shadow-2xl max-h-[90vh] overflow-y-auto"
            >
              <div className="flex justify-between items-center mb-6">
                <h3 className="text-xl font-bold">Detalhes do Boleto</h3>
                <button onClick={() => setViewingProof(null)} className="p-2 bg-slate-100 hover:bg-slate-200 rounded-full text-slate-600 transition-colors">
                  <X size={20} />
                </button>
              </div>
              
              <div className="bg-green-50 p-6 rounded-2xl border border-green-100 text-center mb-6">
                <div className="w-16 h-16 bg-green-100 text-green-600 rounded-full flex items-center justify-center mx-auto mb-4">
                  <Paperclip size={32} />
                </div>
                <p className="font-bold text-slate-800 mb-1">{viewingProof.proofName}</p>
                <p className="text-xs text-slate-500 italic">Arquivo anexado em: {new Date().toLocaleDateString('pt-BR')}</p>
              </div>

              <div className="space-y-3">
                <div className="flex justify-between text-sm">
                  <span className="text-slate-500">Nº Pedido:</span>
                  <span className="font-bold text-slate-800">{viewingProof.orderNumber || '-'}</span>
                </div>
                <div className="flex justify-between text-sm">
                  <span className="text-slate-500">Categoria:</span>
                  <span className="font-bold text-slate-800">{viewingProof.category || 'Outros'}</span>
                </div>
                <div className="flex justify-between text-sm">
                  <span className="text-slate-500">Descrição:</span>
                  <span className="font-bold text-slate-800">{viewingProof.description}</span>
                </div>
                <div className="flex justify-between text-sm">
                  <span className="text-slate-500">Valor Pago:</span>
                  <span className="font-bold text-green-600">R$ {viewingProof.value.toLocaleString('pt-BR')}</span>
                </div>
                <div className="flex justify-between text-sm">
                  <span className="text-slate-500">Data Vencimento:</span>
                  <span className="font-bold text-slate-800">{new Date(viewingProof.dueDate).toLocaleDateString('pt-BR')}</span>
                </div>
              </div>

              <button 
                onClick={() => setViewingProof(null)}
                className="w-full mt-8 bg-slate-900 text-white p-4 rounded-xl font-bold hover:bg-slate-800 transition-colors"
              >
                Fechar
              </button>
            </motion.div>
          </div>
        )}
      </AnimatePresence>

      {/* Modal de Confirmação de Exclusão */}
      <AnimatePresence>
        {itemToDelete && (
          <div className="fixed inset-0 bg-black/50 backdrop-blur-sm flex items-center justify-center p-4 z-[60]">
            <motion.div 
              initial={{ scale: 0.9, opacity: 0 }}
              animate={{ scale: 1, opacity: 1 }}
              exit={{ scale: 0.9, opacity: 0 }}
              className="bg-white rounded-2xl p-8 w-[95%] max-w-sm shadow-2xl max-h-[90vh] overflow-y-auto"
            >
              <div className="flex justify-between items-center mb-6">
                <h3 className="text-xl font-bold text-red-600">Confirmar Exclusão</h3>
                <button onClick={() => { setItemToDelete(null); setDeletePassword(''); setDeleteError(false); }} className="p-2 bg-slate-100 hover:bg-slate-200 rounded-full text-slate-600 transition-colors">
                  <X size={20} />
                </button>
              </div>

              <div className="space-y-4">
                <p className="text-sm text-slate-600">Esta ação é irreversível. Por favor, digite a senha de segurança para continuar.</p>
                
                <div>
                  <label className="block text-xs font-bold text-slate-400 uppercase mb-1">Senha de Segurança</label>
                  <input 
                    type="password"
                    placeholder="Digite a senha..."
                    className={`w-full p-4 bg-slate-50 border rounded-xl outline-none focus:ring-2 transition-all ${deleteError ? 'border-red-500 focus:ring-red-200' : 'border-slate-200 focus:ring-blue-200'}`}
                    value={deletePassword}
                    onChange={(e) => { setDeletePassword(e.target.value); setDeleteError(false); }}
                    onKeyDown={(e) => e.key === 'Enter' && confirmDelete()}
                    autoFocus
                  />
                  {deleteError && <p className="text-xs text-red-500 mt-1 font-bold">Senha incorreta!</p>}
                </div>

                <div className="grid grid-cols-2 gap-3 mt-6">
                  <button 
                    onClick={() => { setItemToDelete(null); setDeletePassword(''); setDeleteError(false); }}
                    className="w-full p-4 rounded-xl font-bold bg-slate-100 text-slate-600 hover:bg-slate-200 transition-all"
                  >
                    Cancelar
                  </button>
                  <button 
                    onClick={confirmDelete}
                    className="w-full p-4 rounded-xl font-bold bg-red-600 text-white hover:bg-red-700 transition-all shadow-lg shadow-red-100"
                  >
                    Excluir
                  </button>
                </div>
              </div>
            </motion.div>
          </div>
        )}
      </AnimatePresence>

      <AnimatePresence>
        {showAdd && (
          <div className="fixed inset-0 bg-black/50 backdrop-blur-sm flex items-center justify-center p-4 z-50">
            <motion.div 
              initial={{ scale: 0.9, opacity: 0 }}
              animate={{ scale: 1, opacity: 1 }}
              exit={{ scale: 0.9, opacity: 0 }}
              className="bg-white rounded-2xl p-8 w-[95%] max-w-md shadow-2xl max-h-[90vh] overflow-y-auto"
            >
              <div className="flex justify-between items-center mb-6">
                <h3 className="text-xl font-bold">Novo Lançamento</h3>
                <button onClick={() => setShowAdd(false)} className="text-slate-400 hover:text-slate-600"><X /></button>
              </div>
              <form onSubmit={handleAdd} className="space-y-4">
                <div>
                  <label className="block text-sm font-medium text-slate-700 mb-1">Tipo</label>
                  <div className="grid grid-cols-2 gap-2">
                    <button 
                      type="button"
                      onClick={() => setNewItem({...newItem, type: 'Receber' as any})}
                      className={`p-2 rounded-xl font-bold border ${newItem.type === 'Receber' ? 'bg-green-50 border-green-200 text-green-600' : 'border-slate-200 text-slate-400'}`}
                    >
                      Receber
                    </button>
                    <button 
                      type="button"
                      onClick={() => setNewItem({...newItem, type: 'Pagar' as any})}
                      className={`p-2 rounded-xl font-bold border ${newItem.type === 'Pagar' ? 'bg-red-50 border-red-200 text-red-600' : 'border-slate-200 text-slate-400'}`}
                    >
                      Pagar
                    </button>
                  </div>
                </div>
                <div>
                  <label className="block text-sm font-medium text-slate-700 mb-1">Categoria</label>
                  <select 
                    className="w-full p-3 bg-slate-50 border border-slate-200 rounded-xl outline-none focus:ring-2 focus:ring-blue-500"
                    value={newItem.category}
                    onChange={e => setNewItem({...newItem, category: e.target.value})}
                  >
                    {categories.map(cat => <option key={cat} value={cat}>{cat}</option>)}
                  </select>
                </div>
                <div>
                  <label className="block text-sm font-medium text-slate-700 mb-1">Descrição</label>
                  <input 
                    required
                    className="w-full p-3 bg-slate-50 border border-slate-200 rounded-xl outline-none focus:ring-2 focus:ring-blue-500"
                    value={newItem.description}
                    onChange={e => setNewItem({...newItem, description: e.target.value})}
                  />
                </div>
                <div className="grid grid-cols-2 gap-4">
                  <div>
                    <label className="block text-sm font-medium text-slate-700 mb-1">Nº Pedido</label>
                    <input 
                      className="w-full p-3 bg-slate-50 border border-slate-200 rounded-xl outline-none focus:ring-2 focus:ring-blue-500"
                      value={newItem.orderNumber}
                      onChange={e => setNewItem({...newItem, orderNumber: e.target.value})}
                    />
                  </div>
                  <div>
                    <label className="block text-sm font-medium text-slate-700 mb-1">Valor (R$)</label>
                    <input 
                      type="number"
                      step="0.01"
                      required
                      className="w-full p-3 bg-slate-50 border border-slate-200 rounded-xl outline-none focus:ring-2 focus:ring-blue-500"
                      value={newItem.value}
                      onChange={e => setNewItem({...newItem, value: Number(e.target.value)})}
                    />
                  </div>
                </div>
                <div className="grid grid-cols-2 gap-4">
                  <div>
                    <label className="block text-sm font-medium text-slate-700 mb-1">Vencimento</label>
                    <input 
                      type="date"
                      required
                      className="w-full p-3 bg-slate-50 border border-slate-200 rounded-xl outline-none focus:ring-2 focus:ring-blue-500"
                      value={newItem.dueDate}
                      onChange={e => setNewItem({...newItem, dueDate: e.target.value})}
                    />
                  </div>
                </div>
                <button type="submit" className="w-full bg-blue-600 text-white p-3 rounded-xl font-bold hover:bg-blue-700 transition-colors">
                  Salvar Lançamento
                </button>
              </form>
            </motion.div>
          </div>
        )}
      </AnimatePresence>
    </div>
  );
};

// --- Main App ---

export default function App() {
  const [user, setUser] = useState<User | null>(null);
  const [loading, setLoading] = useState(true);
  const [activeTab, setActiveTab] = useState<'dashboard' | 'stock' | 'orders' | 'finance' | 'production' | 'clients'>('dashboard');

  useEffect(() => {
    const unsubscribe = onAuthStateChanged(auth, (u) => {
      setUser(u);
      setLoading(false);
    });
    return () => unsubscribe();
  }, []);

  const handleLogin = async () => {
    const provider = new GoogleAuthProvider();
    try {
      await signInWithPopup(auth, provider);
    } catch (error: any) {
      console.error("Login error:", error);
      if (error.code === 'auth/unauthorized-domain') {
        alert(`Domínio não autorizado! Você precisa adicionar este domínio no Firebase Console.\n\nDomínio atual: ${window.location.hostname}\n\nNo Firebase: Authentication > Settings > Authorized Domains`);
      } else {
        alert("Erro ao fazer login: " + error.message);
      }
    }
  };

  const handleLogout = async () => {
    try {
      await signOut(auth);
    } catch (error) {
      console.error("Logout error:", error);
    }
  };

  const [isSidebarOpen, setIsSidebarOpen] = useState(false);
  const [production, setProduction] = useState<ProductionOP[]>([]);
  const [stock, setStock] = useState<StockItem[]>([]);
  const [orders, setOrders] = useState<Order[]>([]);
  const [finance, setFinance] = useState<FinanceItem[]>([]);
  const [clients, setClients] = useState<Client[]>([]);
  const [products, setProducts] = useState<Product[]>([]);
  const [labels, setLabels] = useState<Label[]>([]);
  
  const [capturingPhotoFor, setCapturingPhotoFor] = useState<ProductionOP | null>(null);
  const [pendingQuantity, setPendingQuantity] = useState<number | null>(null);
  const [isProcessingPhoto, setIsProcessingPhoto] = useState(false);
  const [showQuantityModal, setShowQuantityModal] = useState<ProductionOP | null>(null);
  const [tempQuantity, setTempQuantity] = useState<string>('');
  const [forceFinish, setForceFinish] = useState(false);
  const fileInputRef = React.useRef<HTMLInputElement>(null);

  useEffect(() => {
    if (!user) return;

    const unsubProduction = onSnapshot(collection(db, 'production'), (snap) => {
      setProduction(snap.docs.map(doc => ({ ...doc.data(), id: doc.id } as any as ProductionOP)));
    });
    const unsubStock = onSnapshot(collection(db, 'stock'), (snap) => {
      setStock(snap.docs.map(doc => ({ ...doc.data(), id: doc.id } as any as StockItem)));
    });
    const unsubOrders = onSnapshot(collection(db, 'orders'), (snap) => {
      setOrders(snap.docs.map(doc => ({ ...doc.data(), id: doc.id } as any as Order)));
    });
    const unsubFinance = onSnapshot(collection(db, 'finance'), (snap) => {
      setFinance(snap.docs.map(doc => ({ ...doc.data(), id: doc.id } as any as FinanceItem)));
    });
    const unsubClients = onSnapshot(collection(db, 'clients'), (snap) => {
      setClients(snap.docs.map(doc => ({ ...doc.data(), id: doc.id } as any as Client)));
    });
    const unsubProducts = onSnapshot(collection(db, 'products'), (snap) => {
      setProducts(snap.docs.map(doc => ({ ...doc.data(), id: doc.id } as any as Product)));
    });
    const unsubLabels = onSnapshot(collection(db, 'labels'), (snap) => {
      setLabels(snap.docs.map(doc => ({ ...doc.data(), id: doc.id } as any as Label)));
    });

    return () => {
      unsubProduction();
      unsubStock();
      unsubOrders();
      unsubFinance();
      unsubClients();
      unsubProducts();
      unsubLabels();
    };
  }, [user]);

  // Temporary function for backward compatibility with components not yet migrated
  const fetchProduction = async () => {}; 


  const handleAdvanceOP = (op: ProductionOP) => {
    // Sugerir a quantidade restante
    const remaining = op.quantity - (op.finishedQuantity || 0);
    setTempQuantity(remaining > 0 ? remaining.toString() : op.quantity.toString());
    setForceFinish(false);
    setShowQuantityModal(op);
  };

  const confirmQuantity = () => {
    if (!showQuantityModal) return;
    const qty = Number(tempQuantity);
    setPendingQuantity(qty);
    setCapturingPhotoFor(showQuantityModal);
    setShowQuantityModal(null);
    
    // Trigger click after a short delay to ensure modal is closing and focus is back
    setTimeout(() => {
      fileInputRef.current?.click();
    }, 100);
  };

  const handlePhotoCapture = async (e: React.ChangeEvent<HTMLInputElement>) => {
    const file = e.target.files?.[0];
    if (!file || !capturingPhotoFor || pendingQuantity === null) {
      console.error("Dados faltando para captura:", { file, capturingPhotoFor, pendingQuantity });
      setCapturingPhotoFor(null);
      setPendingQuantity(null);
      return;
    }

    setIsProcessingPhoto(true);
    const reader = new FileReader();
    reader.onloadend = async () => {
      const base64Photo = reader.result as string;
      
      // Compressor de imagem usando Canvas para evitar limite de 1MB do Firestore
      const img = new Image();
      img.src = base64Photo;
      img.onload = async () => {
        const canvas = document.createElement('canvas');
        const MAX_WIDTH = 800;
        const MAX_HEIGHT = 800;
        let width = img.width;
        let height = img.height;

        if (width > height) {
          if (width > MAX_WIDTH) {
            height *= MAX_WIDTH / width;
            width = MAX_WIDTH;
          }
        } else {
          if (height > MAX_HEIGHT) {
            width *= MAX_HEIGHT / height;
            height = MAX_HEIGHT;
          }
        }
        canvas.width = width;
        canvas.height = height;
        const ctx = canvas.getContext('2d');
        ctx?.drawImage(img, 0, 0, width, height);
        const compressedPhoto = canvas.toDataURL('image/jpeg', 0.7);

        try {
          await handleUpdateOPStep(capturingPhotoFor.id, 'Finalizar', {
            photo: compressedPhoto,
            finishedQuantity: pendingQuantity,
            forceFinish: forceFinish
          });
          alert('Baixa realizada com sucesso!');
        } catch (err: any) {
          console.error("Erro ao finalizar OP:", err);
          alert('Erro ao finalizar item: ' + err.message);
        } finally {
          setIsProcessingPhoto(false);
          setCapturingPhotoFor(null);
          setPendingQuantity(null);
          setForceFinish(false);
          if (e.target) e.target.value = '';
        }
      };
    };
    reader.readAsDataURL(file);
  };

  const dashboardData = useMemo(() => {
    const now = new Date();
    const currentMonth = now.getMonth();
    const currentYear = now.getFullYear();

    const monthlySales = orders
      .filter((o: any) => {
        const d = new Date(o.date);
        return d.getMonth() === currentMonth && d.getFullYear() === currentYear;
      })
      .reduce((acc: number, o: any) => acc + (o.totalValue || 0), 0);

    const criticalStock = stock.filter((s: any) => s.quantity < (s.minQuantity || 100));

    const overdueBills = finance.filter((f: any) => {
      const dueDate = new Date(f.dueDate);
      return f.status === "Pendente" && dueDate < now;
    });

    const openOrdersCount = orders.filter((o: any) => {
      const orderOPs = production.filter((p: any) => String(p.orderId) === String(o.id));
      return orderOPs.length > 0 && orderOPs.some((p: any) => p.status !== "Entregue");
    }).length;

    return {
      monthlySales,
      openOrdersCount,
      criticalStockCount: criticalStock.length,
      criticalStock,
      overdueBills,
    } as DashboardData;
  }, [orders, stock, finance, production]);

  // --- DB Helpers ---
  const addItem = async (collectionName: string, data: any) => {
    try {
      const docRef = await addDoc(collection(db, collectionName), data);
      await setDoc(docRef, { ...data, id: docRef.id }, { merge: true });
      return { ...data, id: docRef.id };
    } catch (error) {
      console.error(`Error adding to ${collectionName}:`, error);
    }
  };

  const updateItem = async (collectionName: string, id: string, data: any) => {
    try {
      await setDoc(doc(db, collectionName, id), data, { merge: true });
    } catch (error) {
      console.error(`Error updating ${collectionName}:`, error);
    }
  };

  const deleteItem = async (collectionName: string, id: string) => {
    try {
      await deleteDoc(doc(db, collectionName, id));
    } catch (error) {
      console.error(`Error deleting from ${collectionName}:`, error);
    }
  };

  const handleCreateOrder = async (orderData: { clientId: string, clientName: string, items: OrderItem[] }) => {
    const orderId = `${Date.now()}-${Math.floor(Math.random() * 1000)}`;
    const totalValue = orderData.items.reduce((acc, item) => acc + (item.quantity * item.unitPrice), 0);
    const totalWeight = orderData.items.reduce((acc, item) => acc + item.calculatedWeight, 0);

    const newOrder = {
      id: orderId,
      ...orderData,
      totalValue,
      totalWeight,
      status: "Pendente" as const,
      date: new Date().toISOString()
    };

    await setDoc(doc(db, 'orders', orderId), newOrder);

    // Generate OPs
    for (let i = 0; i < orderData.items.length; i++) {
      const item = orderData.items[i];
      const product = products.find(p => p.id === item.productId);
      const opId = `OP-${orderId}-${i}`;
      const newOP: ProductionOP = {
        id: opId,
        orderId: orderId,
        client: orderData.clientName,
        productId: item.productId,
        productName: item.productName,
        productType: product?.type || 'Sacola',
        quantity: item.quantity,
        targetWeight: item.calculatedWeight,
        extrusion: product?.extrusion || '',
        cutting: product?.cutting || '',
        materialMix: product?.materialMix || [],
        status: 'Extrusão',
        history: [{ step: 'Criação', data: { timestamp: new Date().toISOString() } }],
        createdAt: new Date().toISOString()
      };
      await setDoc(doc(db, 'production', opId), newOP);
    }
  };

  const handleUpdateOPStep = async (opId: string, step: string, data: any) => {
    // Busca os dados da OP diretamente do Firestore para garantir que temos o histórico mais recente
    const opRef = doc(db, 'production', opId);
    const opSnap = await getDoc(opRef);
    if (!opSnap.exists()) {
      throw new Error(`Ordem de Produção ${opId} não encontrada. Por favor, tente novamente.`);
    }
    const op = opSnap.data() as ProductionOP;

    const historyEntry = { step, data, timestamp: new Date().toISOString() };
    const newHistory = [...(op.history || []), historyEntry];

    let nextStatus = op.status;
    let updates = { history: newHistory } as any;

    if (step === 'Extrusão') {
      nextStatus = 'Impressão';
      // Deduct stock
      if (data.mainMaterialId) {
        const { mainMaterialId, pigmentId, totalWeight, pigmentPercent } = data;
        const mainQty = totalWeight * (1 - (pigmentPercent || 0) / 100);
        const pigmentQty = totalWeight * ((pigmentPercent || 0) / 100);
        
        const mainItem = stock.find(s => s.id.toString() === mainMaterialId.toString());
        const pigmentItem = stock.find(s => s.id.toString() === pigmentId.toString());
        
        if (mainItem) await updateDoc(doc(db, 'stock', mainItem.id.toString()), { quantity: mainItem.quantity - mainQty });
        if (pigmentItem) await updateDoc(doc(db, 'stock', pigmentItem.id.toString()), { quantity: pigmentItem.quantity - pigmentQty });
      }
    } else if (step === 'Impressão') {
      nextStatus = 'Corte/Solda';
      if (data.inkId) {
        const { inkId, solventId, inkQty, solventQty } = data;
        const inkItem = stock.find(s => s.id.toString() === inkId.toString());
        const solventItem = stock.find(s => s.id.toString() === solventId.toString());
        
        if (inkItem) await updateDoc(doc(db, 'stock', inkItem.id.toString()), { quantity: inkItem.quantity - inkQty });
        if (solventItem) await updateDoc(doc(db, 'stock', solventItem.id.toString()), { quantity: solventItem.quantity - solventQty });
      }
    } else if (step === 'Corte/Solda') {
      nextStatus = 'Expedição';
    } else if (step === 'Expedição' || step === 'Finalizar') {
      const currentFinished = op.finishedQuantity || 0;
      const incrementalFinished = data.finishedQuantity !== undefined ? data.finishedQuantity : (op.quantity - currentFinished);
      const totalFinished = currentFinished + incrementalFinished;
      
      updates.finishedQuantity = totalFinished;
      
      if (totalFinished >= op.quantity || data.forceFinish) {
        nextStatus = 'Finalizado';
        updates.finishedAt = new Date().toISOString();
      } else {
        nextStatus = 'Expedição';
      }

      // Baixa automática do estoque baseada no materialMix se houver (apenas a parte incremental)
      if (op.materialMix && op.materialMix.length > 0) {
        try {
          const unitWeight = (op.targetWeight || 0) / (op.quantity || 1);
          const incrementalWeightUsed = unitWeight * incrementalFinished;

          for (const mix of op.materialMix) {
            const qtyToDeduct = incrementalWeightUsed * ((mix.percentage || 0) / 100);
            const stockItem = stock.find(s => s.id.toString() === mix.materialId.toString());
            
            if (stockItem) {
              const newQty = (stockItem.quantity || 0) - qtyToDeduct;
              await updateDoc(doc(db, 'stock', stockItem.id.toString()), { 
                quantity: newQty 
              });
            }
          }
        } catch (stockErr) {
          console.error("Erro ao dar baixa no estoque:", stockErr);
          // Não bloqueia a finalização da OP se o estoque falhar, mas loga o erro
        }
      }
    }

    if (data.photo) updates.photoUrl = data.photo;
    updates.status = nextStatus;

    await updateDoc(opRef, updates);
  };

  const handleDeliverOrder = async (orderId: string) => {
    const readyOPs = production.filter(p => String(p.orderId) === String(orderId) && p.status === 'Finalizado');
    if (readyOPs.length === 0) throw new Error("Nenhum item pronto para entrega.");

    for (const op of readyOPs) {
      await updateDoc(doc(db, 'production', op.id), { status: 'Entregue' });
    }

    const orderOPs = production.filter(p => String(p.orderId) === String(orderId));
    const allDelivered = orderOPs.every(p => p.status === 'Entregue' || readyOPs.some(rop => rop.id === p.id));
    
    if (allDelivered) {
      await updateDoc(doc(db, 'orders', orderId), { status: 'Entregue' });
    }

    return readyOPs;
  };

  const navItems = [
    { id: 'dashboard', label: 'Dashboard', icon: LayoutDashboard },
    { id: 'clients', label: 'Clientes', icon: Users },
    { id: 'stock', label: 'Estoque', icon: Package },
    { id: 'orders', label: 'Pedidos', icon: ShoppingCart },
    { id: 'production', label: 'Rastreamento', icon: Clock },
    { id: 'finance', label: 'Financeiro', icon: DollarSign },
  ];

  if (loading) {
    return (
      <div className="min-h-screen bg-slate-50 flex items-center justify-center">
        <Loader2 className="animate-spin text-blue-600" size={48} />
      </div>
    );
  }

  if (!user) {
    return (
      <div className="min-h-screen bg-slate-50 flex items-center justify-center p-4">
        <motion.div 
          initial={{ opacity: 0, y: 20 }}
          animate={{ opacity: 1, y: 0 }}
          className="bg-white p-10 rounded-[40px] shadow-2xl max-w-md w-full text-center border border-slate-100"
        >
          <div className="w-24 h-24 bg-blue-600 rounded-[32px] flex items-center justify-center text-white font-black text-5xl mx-auto mb-8 shadow-2xl shadow-blue-200 rotate-3 hover:rotate-0 transition-transform cursor-default">S</div>
          <h1 className="text-4xl font-black text-slate-900 mb-3 tracking-tight">SouPlastic</h1>
          <p className="text-slate-500 font-medium mb-10">Gestão Industrial & Logística</p>
          
          <button 
            onClick={handleLogin}
            className="w-full bg-white border-2 border-slate-100 text-slate-700 p-5 rounded-[24px] font-bold flex items-center justify-center gap-4 hover:bg-slate-50 hover:border-slate-200 transition-all shadow-sm active:scale-[0.98]"
          >
            <img src="https://www.gstatic.com/firebasejs/ui/2.0.0/images/auth/google.svg" alt="Google" className="w-6 h-6" referrerPolicy="no-referrer" />
            Entrar com Google
          </button>
          
          <div className="mt-10 p-4 bg-slate-50 rounded-2xl border border-slate-100">
            <p className="text-[11px] text-slate-400 uppercase tracking-widest font-bold mb-2">Nota de Acesso</p>
            <p className="text-xs text-slate-500 leading-relaxed">
              Se o login não aparecer ou fechar sozinho, certifique-se de que o navegador não está bloqueando janelas pop-up. Se estiver usando Railway, verifique se o domínio está autorizado no Firebase Console.
            </p>
          </div>
        </motion.div>
      </div>
    );
  }

  return (
    <div className="min-h-screen bg-slate-50 flex font-sans text-slate-900">
      {/* Sidebar Mobile Overlay */}
      <AnimatePresence>
        {isSidebarOpen && (
          <motion.div 
            initial={{ opacity: 0 }}
            animate={{ opacity: 1 }}
            exit={{ opacity: 0 }}
            onClick={() => setIsSidebarOpen(false)}
            className="fixed inset-0 bg-slate-900/40 backdrop-blur-sm z-40 lg:hidden"
          />
        )}
      </AnimatePresence>

      {/* Sidebar */}
      <aside className={`
        fixed inset-y-0 left-0 w-64 bg-white border-r border-slate-200 z-50 transition-transform duration-300 lg:translate-x-0 lg:static
        ${isSidebarOpen ? 'translate-x-0' : '-translate-x-full'}
      `}>
        <div className="p-6">
          <div className="flex items-center gap-3 mb-10">
            <div className="w-10 h-10 bg-blue-600 rounded-xl flex items-center justify-center text-white font-black text-xl">S</div>
            <span className="text-xl font-black tracking-tight text-slate-800">SouPlastic</span>
          </div>

          <nav className="space-y-2">
            {navItems.map(item => (
              <button
                key={item.id}
                onClick={() => {
                  setActiveTab(item.id as any);
                  setIsSidebarOpen(false);
                }}
                className={`
                  w-full flex items-center gap-3 px-4 py-3 rounded-xl font-semibold transition-all
                  ${activeTab === item.id 
                    ? 'bg-blue-50 text-blue-600 shadow-sm' 
                    : 'text-slate-400 hover:bg-slate-50 hover:text-slate-600'}
                `}
              >
                <item.icon size={20} />
                {item.label}
                {activeTab === item.id && (
                  <motion.div layoutId="active-pill" className="ml-auto">
                    <ChevronRight size={16} />
                  </motion.div>
                )}
              </button>
            ))}
          </nav>
        </div>

        <div className="absolute bottom-0 left-0 w-full p-6">
          <div className="p-4 bg-slate-50 rounded-2xl border border-slate-100">
            <p className="text-xs font-bold text-slate-400 uppercase mb-1">Usuário</p>
            <p className="text-sm font-bold text-slate-700 truncate">{user?.displayName || 'Colaborador'}</p>
            <button 
              onClick={handleLogout}
              className="mt-3 w-full flex items-center justify-center gap-2 px-3 py-2 bg-red-50 text-red-600 rounded-lg text-xs font-bold hover:bg-red-100 transition-colors"
            >
              <X size={14} /> Sair do Sistema
            </button>
          </div>
        </div>
      </aside>

      {/* Main Content */}
      <main className="flex-1 flex flex-col min-w-0">
        <header className="h-16 bg-white border-b border-slate-200 flex items-center justify-between px-6 lg:hidden">
          <div className="flex items-center gap-3">
            <div className="w-8 h-8 bg-blue-600 rounded-lg flex items-center justify-center text-white font-black">S</div>
            <span className="font-black tracking-tight">SouPlastic</span>
          </div>
          <button onClick={() => setIsSidebarOpen(true)} className="p-2 text-slate-600">
            <Menu size={24} />
          </button>
        </header>

        <div className="p-6 lg:p-10 max-w-7xl mx-auto w-full">
          <AnimatePresence mode="wait">
            <motion.div
              key={activeTab}
              initial={{ opacity: 0, x: 10 }}
              animate={{ opacity: 1, x: 0 }}
              exit={{ opacity: 0, x: -10 }}
              transition={{ duration: 0.2 }}
            >
              {activeTab === 'dashboard' && <Dashboard data={dashboardData} />}
              {activeTab === 'clients' && (
                <Clients 
                  clients={clients} 
                  onAdd={(data) => addItem('clients', data)} 
                />
              )}
              {activeTab === 'stock' && (
                <Stock 
                  stock={stock} 
                  labels={labels}
                  onAddItem={(data) => addItem('stock', data)}
                  onUpdateItem={(id, data, coll) => updateItem(coll || 'stock', id, data)}
                  onDeleteItem={(id) => deleteItem('stock', id)}
                />
              )}
              {activeTab === 'orders' && (
                <Orders 
                  orders={orders}
                  clients={clients}
                  products={products}
                  stock={stock}
                  production={production} 
                  onAdvanceOP={handleAdvanceOP} 
                  onRefreshProduction={() => {}} // No-op, handled by onSnapshot
                  onCreateOrder={handleCreateOrder}
                  onDeleteOrder={(id) => deleteItem('orders', id)}
                  onDeliverOrder={handleDeliverOrder}
                  onAddItem={addItem}
                />
              )}
              {activeTab === 'production' && (
                <Production 
                  ops={production} 
                  onAdvanceOP={handleAdvanceOP} 
                  onRefreshProduction={() => {}}
                  onAddOP={(data) => addItem('production', data)}
                />
              )}
              {activeTab === 'finance' && (
                <Finance 
                  finance={finance}
                  onAdd={(data) => addItem('finance', data)}
                  onAddBulk={async (items) => {
                    for (const item of items) {
                      await addItem('finance', item);
                    }
                  }}
                  onUpdate={(id, data) => updateItem('finance', id, data)}
                  onDelete={(id) => deleteItem('finance', id)}
                />
              )}
            </motion.div>
          </AnimatePresence>
        </div>

        {/* Modals e Overlays */}
        <AnimatePresence>
          {/* Global Processing Loader */}
          {isProcessingPhoto && (
            <motion.div 
              key="loader-overlay"
              initial={{ opacity: 0 }}
              animate={{ opacity: 1 }}
              exit={{ opacity: 0 }}
              className="fixed inset-0 bg-slate-900/60 backdrop-blur-md z-[100] flex flex-col items-center justify-center text-white p-6 text-center"
            >
              <div className="w-24 h-24 bg-blue-600 rounded-full flex items-center justify-center mb-6 shadow-2xl shadow-blue-500/50">
                <Loader2 className="animate-spin" size={48} />
              </div>
              <h2 className="text-3xl font-black mb-2">Processando Produção</h2>
              <p className="text-blue-100 max-w-xs leading-relaxed font-medium">
                Estamos salvando as informações e a foto no sistema. Por favor, não feche esta janela.
              </p>
            </motion.div>
          )}

          {showQuantityModal && (
            <div key="quantity-modal" className="fixed inset-0 bg-slate-900/60 backdrop-blur-sm flex items-center justify-center p-4 z-[60]">
              <motion.div 
                initial={{ scale: 0.9, opacity: 0 }}
                animate={{ scale: 1, opacity: 1 }}
                exit={{ scale: 0.9, opacity: 0 }}
                className="bg-white rounded-3xl p-8 w-full max-w-sm shadow-2xl"
              >
                <h3 className="text-xl font-bold text-slate-900 mb-2">Quantidade Produzida</h3>
                <div className="text-sm text-slate-500 mb-6 flex flex-col gap-1">
                  <span className="flex justify-between">
                    <span>Pedido:</span>
                    <span className="font-bold">{showQuantityModal.quantity} un</span>
                  </span>
                  {showQuantityModal.finishedQuantity! > 0 && (
                    <span className="flex justify-between text-blue-600">
                      <span>Já produzido:</span>
                      <span className="font-bold">{showQuantityModal.finishedQuantity} un</span>
                    </span>
                  )}
                  <span className="flex justify-between text-slate-400">
                    <span>Restante:</span>
                    <span className="font-bold">{(showQuantityModal.quantity - (showQuantityModal.finishedQuantity || 0))} un</span>
                  </span>
                </div>
                
                <input 
                  type="number"
                  className="w-full p-4 bg-slate-50 border border-slate-200 rounded-2xl text-2xl font-black text-center outline-none focus:ring-2 focus:ring-blue-500 mb-4"
                  value={tempQuantity}
                  onChange={e => setTempQuantity(e.target.value)}
                  autoFocus
                />

                <label className="flex items-center gap-3 p-4 bg-amber-50 rounded-2xl border border-amber-100 mb-6 cursor-pointer select-none">
                  <input 
                    type="checkbox" 
                    className="w-5 h-5 rounded border-amber-300 text-amber-600 focus:ring-amber-500" 
                    checked={forceFinish}
                    onChange={e => setForceFinish(e.target.checked)}
                  />
                  <div className="flex flex-col">
                    <span className="text-xs font-black text-amber-700 uppercase">Encerrar este item</span>
                    <span className="text-[10px] text-amber-600 font-medium">Marcar como finalizado mesmo se a quantidade for menor</span>
                  </div>
                </label>
                
                <div className="grid grid-cols-2 gap-3">
                  <button 
                    onClick={() => setShowQuantityModal(null)}
                    className="p-4 rounded-2xl font-bold text-slate-400 hover:bg-slate-50 transition-all"
                  >
                    Cancelar
                  </button>
                  <button 
                    onClick={confirmQuantity}
                    className="p-4 rounded-2xl font-bold bg-blue-600 text-white hover:bg-blue-700 transition-all shadow-lg shadow-blue-100"
                  >
                    Confirmar
                  </button>
                </div>
              </motion.div>
            </div>
          )}
        </AnimatePresence>

        {/* Hidden File Input for Photo Capture */}
        <input 
          type="file" 
          accept="image/*" 
          capture="environment" 
          className="hidden" 
          ref={fileInputRef} 
          onChange={handlePhotoCapture} 
        />
      </main>
    </div>
  );
}
