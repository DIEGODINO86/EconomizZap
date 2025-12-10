import React, { useState, useEffect, useRef } from "react";
import { createRoot } from "react-dom/client";
import { GoogleGenAI, Type, Schema } from "@google/genai";
import * as XLSX from "xlsx";
import mammoth from "mammoth";
import { jsPDF } from "jspdf";
import html2canvas from "html2canvas";
import { 
  Camera, 
  ShoppingCart, 
  List as ListIcon, 
  FileText, 
  Plus, 
  Trash2, 
  AlertCircle, 
  Check, 
  X,
  ScanLine,
  Upload,
  ChevronRight,
  Calculator,
  Save,
  FileUp,
  FileSpreadsheet,
  FileType,
  Image as ImageIcon,
  ImagePlus,
  Minus,
  Edit2,
  Share2,
  TrendingDown,
  Download,
  ClipboardList
} from "lucide-react";

// --- Types ---
interface Product {
  id: string;
  name: string;
  brand: string;
  price: number;
  quantity: number;
  unit_measure: string | null;
  measure_amount: number | null;
  price_per_unit?: number;
  category_key?: string; // Used for comparison
  image_url?: string;
  is_manual?: boolean;
}

interface ChecklistItem {
  id: string;
  text: string;
  checked: boolean;
}

type ViewState = "dashboard" | "scanner" | "list" | "report";

// --- AI Configuration ---
const ai = new GoogleGenAI({ apiKey: process.env.API_KEY });
const MODEL_NAME = "gemini-2.5-flash";

// --- Helper Functions ---
const generateId = () => Math.random().toString(36).substr(2, 9);

const formatCurrency = (val: number) => 
  new Intl.NumberFormat('pt-BR', { style: 'currency', currency: 'BRL' }).format(val);

const normalizeUnit = (unit: string, amount: number): { unit: string, factor: number } => {
  const u = unit.toLowerCase().trim();
  if (['g', 'gramas', 'grama'].includes(u)) return { unit: 'kg', factor: 0.001 };
  if (['ml', 'mililitros'].includes(u)) return { unit: 'l', factor: 0.001 };
  if (['kg', 'quilo', 'l', 'litro', 'un', 'unidade'].includes(u)) return { unit: u, factor: 1 };
  return { unit: 'un', factor: 1 };
};

// Check if a checklist item text is present in a cart product name (fuzzy match)
const isItemInList = (productName: string, checklist: ChecklistItem[]) => {
  const normalizedName = productName.toLowerCase();
  return checklist.some(item => !item.checked && normalizedName.includes(item.text.toLowerCase()));
};

// Check if a checklist item is already in the cart
const isItemInCart = (itemText: string, cartItems: Product[]) => {
  const normalizedText = itemText.toLowerCase();
  return cartItems.some(p => p.name.toLowerCase().includes(normalizedText));
};

// File Reading Helpers
const readFileAsBase64 = (file: File): Promise<string> => {
  return new Promise((resolve, reject) => {
    const reader = new FileReader();
    reader.onload = () => resolve((reader.result as string).split(',')[1]);
    reader.onerror = reject;
    reader.readAsDataURL(file);
  });
};

const readFileAsArrayBuffer = (file: File): Promise<ArrayBuffer> => {
  return new Promise((resolve, reject) => {
    const reader = new FileReader();
    reader.onload = () => resolve(reader.result as ArrayBuffer);
    reader.onerror = reject;
    reader.readAsArrayBuffer(file);
  });
};

const readFileAsText = (file: File): Promise<string> => {
  return new Promise((resolve, reject) => {
    const reader = new FileReader();
    reader.onload = () => resolve(reader.result as string);
    reader.onerror = reject;
    reader.readAsText(file);
  });
};

// --- Components ---

const App = () => {
  // --- State ---
  const [view, setView] = useState<ViewState>("dashboard");
  const [budget, setBudget] = useState<number>(0);
  const [items, setItems] = useState<Product[]>([]);
  const [checklist, setChecklist] = useState<ChecklistItem[]>([]);
  const [isProcessing, setIsProcessing] = useState(false);
  const [notification, setNotification] = useState<{msg: string, type: 'error' | 'success'} | null>(null);
  
  // Manual Entry State
  const [showManualEntry, setShowManualEntry] = useState(false);
  const [manualItem, setManualItem] = useState({ name: '', price: '', quantity: '1' });

  const dashboardFileInputRef = useRef<HTMLInputElement>(null);

  // Derived State
  const totalSpent = items.reduce((acc, item) => acc + (item.price * item.quantity), 0);
  const remainingBudget = budget - totalSpent;
  const budgetProgress = budget > 0 ? (totalSpent / budget) * 100 : 0;

  // Persist State
  useEffect(() => {
    const saved = localStorage.getItem("marketmaster_data");
    if (saved) {
      const data = JSON.parse(saved);
      setBudget(data.budget || 0);
      setItems(data.items || []);
      setChecklist(data.checklist || []);
    }
  }, []);

  useEffect(() => {
    localStorage.setItem("marketmaster_data", JSON.stringify({ budget, items, checklist }));
  }, [budget, items, checklist]);

  // --- Notifications ---
  const showNotification = (msg: string, type: 'error' | 'success' = 'success') => {
    setNotification({ msg, type });
    setTimeout(() => setNotification(null), 3000);
  };

  // --- Actions ---

  const handleScanProduct = async (imagesInput: string | string[]) => {
    setIsProcessing(true);
    try {
      // Handle both single string (camera) and array (multiple upload)
      const imagesBase64 = Array.isArray(imagesInput) ? imagesInput : [imagesInput];

      // Updated Schema to accept a LIST of products
      const productListSchema: Schema = {
        type: Type.OBJECT,
        properties: {
          products: {
            type: Type.ARRAY,
            items: {
              type: Type.OBJECT,
              properties: {
                name: { type: Type.STRING, description: "Generic product name (e.g. Rice, Soap)" },
                brand: { type: Type.STRING, description: "Brand name if visible" },
                total_price: { type: Type.NUMBER, description: "Price found on label/tag" },
                unit_measure: { type: Type.STRING, enum: ["kg", "g", "l", "ml", "un"], description: "Unit of measurement" },
                measure_amount: { type: Type.NUMBER, description: "Amount of the unit (e.g. 1 for 1kg)" },
              },
              required: ["name", "total_price"],
            }
          }
        }
      };

      // Construct content parts dynamically
      const contentParts: any[] = imagesBase64.map(img => ({
        inlineData: { mimeType: "image/jpeg", data: img }
      }));
      
      contentParts.push({ 
        text: "Analyze these images. They could be product tags, shelves, or receipts. Extract all distinct products found with their names, brands, prices, and quantities/units." 
      });

      const result = await ai.models.generateContent({
        model: MODEL_NAME,
        contents: {
          parts: contentParts
        },
        config: {
          responseMimeType: "application/json",
          responseSchema: productListSchema,
        }
      });

      const data = JSON.parse(result.text || "{}");
      
      if (!data.products || data.products.length === 0) {
        throw new Error("Could not detect product details.");
      }

      const newProducts: Product[] = [];

      for (const p of data.products) {
        // Calculate price per unit
        let pricePerUnit = 0;
        let unitInfo = { unit: 'un', factor: 1 };
        
        if (p.unit_measure && p.measure_amount) {
          unitInfo = normalizeUnit(p.unit_measure, p.measure_amount);
          const normalizedAmount = p.measure_amount * unitInfo.factor;
          pricePerUnit = p.total_price / normalizedAmount;
        }

        newProducts.push({
          id: generateId(),
          name: p.name,
          brand: p.brand || "",
          price: p.total_price,
          quantity: 1,
          unit_measure: unitInfo.unit,
          measure_amount: p.measure_amount,
          price_per_unit: pricePerUnit,
          // Comparison key: first word of name (simplified logic)
          category_key: p.name.trim().toLowerCase().split(' ')[0], 
          // Use the first image as thumbnail if available
          image_url: imagesBase64.length > 0 ? `data:image/jpeg;base64,${imagesBase64[0]}` : undefined
        });
      }

      setItems(prev => [...prev, ...newProducts]);
      
      if (newProducts.length === 1) {
        showNotification(`Adicionado: ${newProducts[0].name} - ${formatCurrency(newProducts[0].price)}`);
      } else {
        showNotification(`${newProducts.length} produtos adicionados!`);
      }
      
      setView("dashboard"); 
    } catch (e) {
      console.error(e);
      showNotification("Erro ao escanear. Tente novamente.", "error");
    } finally {
      setIsProcessing(false);
    }
  };

  const handleDashboardImageUpload = async (e: React.ChangeEvent<HTMLInputElement>) => {
    const files = e.target.files;
    if (!files || files.length === 0) return;
    
    setIsProcessing(true); // Start loading immediately
    try {
      const promises = Array.from(files).map(file => readFileAsBase64(file));
      const imagesBase64 = await Promise.all(promises);
      await handleScanProduct(imagesBase64);
    } catch (err) {
      console.error(err);
      showNotification("Erro ao ler imagens", "error");
      setIsProcessing(false);
    }
    if (dashboardFileInputRef.current) dashboardFileInputRef.current.value = '';
  };

  const handleManualAdd = () => {
    if (!manualItem.name || !manualItem.price) return;
    const price = parseFloat(manualItem.price.replace(',', '.'));
    const qty = parseInt(manualItem.quantity) || 1;

    const newProduct: Product = {
      id: generateId(),
      name: manualItem.name,
      brand: 'Manual',
      price: price,
      quantity: qty,
      unit_measure: 'un',
      measure_amount: 1,
      category_key: manualItem.name.trim().toLowerCase().split(' ')[0],
      is_manual: true
    };
    
    setItems(prev => [...prev, newProduct]);
    setManualItem({ name: '', price: '', quantity: '1' });
    setShowManualEntry(false);
    showNotification("Item adicionado manualmente!");
  };

  /**
   * Universal list parser.
   */
  const handleParseList = async (content: string, mimeType: string = 'text/plain') => {
    setIsProcessing(true);
    try {
      const parts = [];
      
      if (mimeType.startsWith("image/") || mimeType === "application/pdf") {
        parts.push({ inlineData: { mimeType: mimeType, data: content } });
        parts.push({ text: "Extract a shopping list from this file. Return a JSON object with an 'items' array containing the product names as strings." });
      } else {
        parts.push({ text: `Extract a shopping list from the following text data. Return a JSON object with an 'items' array containing the product names as strings.\n\nDATA:\n${content}` });
      }

      const listSchema: Schema = {
        type: Type.OBJECT,
        properties: {
          items: { type: Type.ARRAY, items: { type: Type.STRING } }
        }
      };

      const result = await ai.models.generateContent({
        model: MODEL_NAME,
        contents: { parts },
        config: {
          responseMimeType: "application/json",
          responseSchema: listSchema,
        }
      });

      const data = JSON.parse(result.text || "{}");
      if (data.items && Array.isArray(data.items)) {
        const newItems = data.items.map((text: string) => ({
          id: generateId(),
          text,
          checked: false
        }));
        setChecklist(prev => [...prev, ...newItems]);
        showNotification(`${newItems.length} itens importados!`);
        setView("list");
      } else {
        throw new Error("Formato inválido");
      }
    } catch (e) {
      console.error(e);
      showNotification("Erro ao processar lista. Tente novamente.", "error");
    } finally {
      setIsProcessing(false);
    }
  };

  const deleteItem = (id: string) => {
    setItems(prev => prev.filter(i => i.id !== id));
  };

  const updateQuantity = (id: string, delta: number) => {
    setItems(prev => prev.map(i => {
      if (i.id === id) {
        const newQ = i.quantity + delta;
        return newQ > 0 ? { ...i, quantity: newQ } : i;
      }
      return i;
    }));
  };

  const toggleChecklistItem = (id: string) => {
    setChecklist(prev => prev.map(i => i.id === id ? { ...i, checked: !i.checked } : i));
  };

  const copySummary = () => {
    const lines = [
      `🛒 *Resumo MarketMaster*`,
      `📅 ${new Date().toLocaleDateString()}`,
      ``,
      ...items.map(i => `• ${i.quantity}x ${i.name} (${formatCurrency(i.price)})`),
      ``,
      `💰 *Total: ${formatCurrency(totalSpent)}*`,
      remainingBudget < 0 ? `⚠️ Estourou: ${formatCurrency(Math.abs(remainingBudget))}` : `✅ Restante: ${formatCurrency(remainingBudget)}`
    ];
    navigator.clipboard.writeText(lines.join('\n'));
    showNotification("Resumo copiado para área de transferência!");
  };

  // --- Render Helpers ---

  // Comparison Logic: Find items that are the "best deal" in their category
  const getBestDealIds = () => {
    const deals: Record<string, { id: string, price: number }> = {};
    
    // Group by category key
    items.forEach(item => {
      if (!item.category_key || !item.price_per_unit) return;
      
      const key = item.category_key;
      // If no deal found yet, or this item is cheaper per unit
      if (!deals[key] || item.price_per_unit < deals[key].price) {
        deals[key] = { id: item.id, price: item.price_per_unit };
      }
    });

    // Only return IDs where there is actually a comparison (more than 1 item in category)
    const categoryCounts = items.reduce((acc, i) => {
      if (i.category_key) acc[i.category_key] = (acc[i.category_key] || 0) + 1;
      return acc;
    }, {} as Record<string, number>);

    return new Set(
      Object.entries(deals)
        .filter(([key]) => (categoryCounts[key] || 0) > 1) // Only highlight if >1 item to compare
        .map(([, val]) => val.id)
    );
  };

  const bestDealIds = getBestDealIds();

  // Dynamic Budget Color Logic
  const getBudgetColorClass = () => {
    if (remainingBudget < 0) return "text-red-600";
    if (budget > 0 && remainingBudget < budget * 0.2) return "text-orange-500";
    return "text-green-600";
  };

  const getProgressBarColor = () => {
    if (remainingBudget < 0) return "bg-red-600";
    if (budget > 0 && remainingBudget < budget * 0.2) return "bg-orange-500";
    return "bg-green-500";
  };

  return (
    <div className="min-h-screen pb-20 relative">
      {/* --- Notification Toast --- */}
      {notification && (
        <div className={`fixed top-4 left-4 right-4 z-50 p-4 rounded-lg shadow-lg text-white text-center transition-all transform ${notification.type === 'error' ? 'bg-red-500' : 'bg-emerald-600'}`}>
          {notification.msg}
        </div>
      )}

      {/* --- Global Processing Loader (for Dashboard) --- */}
      {isProcessing && view === 'dashboard' && (
        <div className="fixed inset-0 bg-black/50 z-[60] flex flex-col items-center justify-center text-white backdrop-blur-sm">
          <div className="w-12 h-12 border-4 border-emerald-500 border-t-transparent rounded-full animate-spin mb-4"></div>
          <p className="font-medium">Processando...</p>
        </div>
      )}

      {/* --- Header / Budget Control --- */}
      <header className="bg-white p-4 shadow-sm sticky top-0 z-30 no-print">
        <div className="flex justify-between items-center mb-2">
          <h1 className="font-bold text-xl text-slate-800 flex items-center gap-2">
            <ShoppingCart className="w-6 h-6 text-emerald-600" />
            MarketMaster
          </h1>
          <div className="flex gap-3">
             <button onClick={copySummary} className="text-slate-500 hover:text-emerald-600 transition-colors">
               <Share2 className="w-5 h-5" />
             </button>
             <button onClick={() => setView("report")} className="text-sm text-emerald-600 font-medium hover:underline">
               Relatório
             </button>
          </div>
        </div>
        
        <div className="bg-slate-50 rounded-xl p-4 border border-slate-200">
          <div className="flex justify-between items-end mb-1">
            <span className="text-xs text-slate-500 font-semibold uppercase tracking-wider">Saldo do Dia</span>
            <div className={`text-2xl font-bold transition-colors duration-300 ${getBudgetColorClass()}`}>
              {formatCurrency(remainingBudget)}
            </div>
          </div>
          
          <div className="w-full bg-slate-200 rounded-full h-2.5 mb-2 overflow-hidden">
            <div 
              className={`h-2.5 rounded-full transition-all duration-500 ${getProgressBarColor()}`} 
              style={{ width: `${Math.min(budgetProgress, 100)}%` }}
            ></div>
          </div>

          <div className="flex justify-between text-xs text-slate-500">
            <span>Gasto: {formatCurrency(totalSpent)}</span>
            <div className="flex items-center gap-2">
              <span>Meta:</span>
              <input 
                type="number" 
                value={budget} 
                onChange={(e) => setBudget(parseFloat(e.target.value) || 0)}
                className="w-20 bg-white border border-slate-300 rounded px-1 py-0.5 text-right focus:outline-none focus:border-emerald-500"
              />
            </div>
          </div>
          
          {remainingBudget < 0 && (
             <div className="mt-2 flex items-center gap-1 text-xs text-red-600 font-medium animate-pulse">
               <AlertCircle className="w-3 h-3" />
               Orçamento excedido!
             </div>
          )}
        </div>
      </header>

      {/* --- Main Content Area --- */}
      <main className="p-4 no-print">
        
        {view === "dashboard" && (
          <div className="space-y-4">
             {/* Action Bar */}
             <div className="flex gap-2 mb-2">
                <button 
                  onClick={() => dashboardFileInputRef.current?.click()}
                  className="flex-1 bg-white border border-emerald-100 hover:bg-emerald-50 text-emerald-700 py-3 rounded-xl shadow-sm flex items-center justify-center gap-2 text-sm font-medium active:scale-95 transition-all"
                >
                  <ImagePlus className="w-5 h-5" />
                  Enviar Foto
                </button>
                <input 
                  ref={dashboardFileInputRef}
                  type="file"
                  accept="image/*"
                  multiple // Allow multiple files
                  className="hidden"
                  onChange={handleDashboardImageUpload}
                />
                 <button 
                  onClick={() => setShowManualEntry(!showManualEntry)}
                  className="px-4 bg-slate-100 border border-slate-200 text-slate-600 rounded-xl hover:bg-slate-200 active:scale-95 transition-all"
                >
                   {showManualEntry ? <X className="w-5 h-5"/> : <Edit2 className="w-5 h-5"/>}
                </button>
            </div>

            {/* Manual Entry Form */}
            {showManualEntry && (
              <div className="bg-white p-3 rounded-xl shadow-sm border border-slate-200 animate-in fade-in slide-in-from-top-2">
                <h3 className="text-sm font-semibold text-slate-700 mb-2">Adicionar Manualmente</h3>
                <div className="flex gap-2 mb-2">
                  <input 
                    placeholder="Nome do produto" 
                    className="flex-grow p-2 border border-slate-200 rounded text-sm"
                    value={manualItem.name}
                    onChange={(e) => setManualItem({...manualItem, name: e.target.value})}
                  />
                  <input 
                    placeholder="Qtd" 
                    type="number"
                    className="w-16 p-2 border border-slate-200 rounded text-sm"
                    value={manualItem.quantity}
                    onChange={(e) => setManualItem({...manualItem, quantity: e.target.value})}
                  />
                </div>
                <div className="flex gap-2">
                   <input 
                    placeholder="Preço (R$)" 
                    type="number"
                    className="flex-grow p-2 border border-slate-200 rounded text-sm"
                    value={manualItem.price}
                    onChange={(e) => setManualItem({...manualItem, price: e.target.value})}
                  />
                  <button onClick={handleManualAdd} className="bg-emerald-600 text-white px-4 rounded text-sm font-medium">Adicionar</button>
                </div>
              </div>
            )}

            {items.length === 0 ? (
              <div className="text-center py-10 opacity-50">
                <ScanLine className="w-16 h-16 mx-auto mb-2 text-slate-400" />
                <p className="text-slate-500">Seu carrinho está vazio.</p>
                <p className="text-xs text-slate-400">Use o scanner ou adicione itens manualmente.</p>
              </div>
            ) : (
              <div className="space-y-2">
                {items.map((item) => {
                  const isBestDeal = bestDealIds.has(item.id);
                  const inChecklist = isItemInList(item.name, checklist);
                  return (
                    <div key={item.id} className={`bg-white p-3 rounded-lg shadow-sm border flex flex-col relative overflow-visible ${isBestDeal ? 'border-emerald-400 ring-1 ring-emerald-100' : 'border-slate-100'}`}>
                      {/* Badges */}
                      <div className="absolute -top-2 right-0 flex gap-1 z-10">
                        {isBestDeal && (
                          <div className="bg-emerald-500 text-white text-[10px] font-bold px-2 py-0.5 rounded-full shadow-sm flex items-center gap-1">
                            <TrendingDown className="w-3 h-3" />
                            Melhor Preço
                          </div>
                        )}
                        {inChecklist && (
                          <div className="bg-indigo-500 text-white text-[10px] font-bold px-2 py-0.5 rounded-full shadow-sm flex items-center gap-1">
                            <ClipboardList className="w-3 h-3" />
                            Na Lista
                          </div>
                        )}
                      </div>

                      {/* Content without Image */}
                      <div className="flex justify-between items-start mb-1">
                        <div className="pr-16">
                          <h3 className="font-semibold text-slate-800 leading-tight">{item.name}</h3>
                          <div className="text-xs text-slate-500 flex gap-1 items-center mt-0.5">
                             {item.brand && <span>{item.brand}</span>}
                             {item.brand && <span>•</span>}
                             <span>{item.measure_amount}{item.unit_measure}</span>
                          </div>
                        </div>
                        <div className="text-right flex-shrink-0">
                           <span className="font-bold text-slate-700 block">{formatCurrency(item.price * item.quantity)}</span>
                           {item.quantity > 1 && <span className="text-[10px] text-slate-400 block">{formatCurrency(item.price)} un.</span>}
                        </div>
                      </div>

                      <div className="flex justify-between items-center mt-2 border-t border-slate-50 pt-2">
                        <div className="text-[10px] text-slate-400">
                            {item.price_per_unit ? `${formatCurrency(item.price_per_unit)}/${item.unit_measure === 'g' || item.unit_measure === 'ml' ? 'kg/L' : item.unit_measure}` : ''}
                        </div>
                        
                        {/* Controls */}
                        <div className="flex items-center gap-3">
                           <div className="flex items-center gap-1 bg-slate-50 rounded-lg p-0.5 border border-slate-200 h-7">
                              <button onClick={() => updateQuantity(item.id, -1)} className="p-1 hover:bg-white rounded-md transition-colors text-slate-500">
                                 <Minus className="w-3 h-3" />
                              </button>
                              <span className="text-xs font-semibold w-5 text-center">{item.quantity}</span>
                              <button onClick={() => updateQuantity(item.id, 1)} className="p-1 hover:bg-white rounded-md transition-colors text-emerald-600">
                                 <Plus className="w-3 h-3" />
                              </button>
                           </div>
                           <button onClick={() => deleteItem(item.id)} className="text-red-400 hover:text-red-600 p-1">
                             <Trash2 className="w-4 h-4" />
                           </button>
                        </div>
                      </div>
                    </div>
                  );
                })}
              </div>
            )}
          </div>
        )}

        {view === "scanner" && <Scanner onCapture={(img: string) => handleScanProduct(img)} onCancel={() => setView("dashboard")} isProcessing={isProcessing} />}

        {view === "list" && (
          <ChecklistManager 
            items={checklist} 
            cartItems={items}
            onToggle={toggleChecklistItem} 
            onImport={handleParseList}
            isProcessing={isProcessing}
          />
        )}

        {view === "report" && <ReportView budget={budget} totalSpent={totalSpent} items={items} checklist={checklist} onClose={() => setView("dashboard")} />}

      </main>

      {/* --- Bottom Navigation --- */}
      <nav className="fixed bottom-0 left-0 right-0 bg-white border-t border-slate-200 flex justify-around p-3 pb-6 z-40 no-print">
        <NavButton active={view === "dashboard"} onClick={() => setView("dashboard")} icon={<ShoppingCart />} label="Carrinho" />
        <div className="relative -top-6">
          <button 
            onClick={() => setView("scanner")}
            className="bg-emerald-600 text-white p-4 rounded-full shadow-lg hover:bg-emerald-700 transition-transform active:scale-95 flex items-center justify-center"
          >
            <Camera className="w-7 h-7" />
          </button>
        </div>
        <NavButton active={view === "list"} onClick={() => setView("list")} icon={<ListIcon />} label="Lista" />
      </nav>
    </div>
  );
};

// --- Sub-Components ---

const NavButton = ({ active, onClick, icon, label }: any) => (
  <button onClick={onClick} className={`flex flex-col items-center gap-1 ${active ? 'text-emerald-600' : 'text-slate-400'}`}>
    {React.cloneElement(icon, { className: "w-6 h-6" })}
    <span className="text-[10px] font-medium">{label}</span>
  </button>
);

const ShoppingBasketIcon = ({className}: {className?: string}) => (
  <svg className={className} xmlns="http://www.w3.org/2000/svg" width="24" height="24" viewBox="0 0 24 24" fill="none" stroke="currentColor" strokeWidth="2" strokeLinecap="round" strokeLinejoin="round"><path d="m5 11 4-7"/><path d="m19 11-4-7"/><path d="M2 11h20"/><path d="m3.5 11 1.6 7.4a2 2 0 0 0 2 1.6h9.8c.9 0 1.8-.7 2-1.6l1.7-7.4"/><path d="m9 11 1 9"/><path d="m4.5 15.5h15"/><path d="m15 11-1 9"/></svg>
);

const Scanner = ({ onCapture, onCancel, isProcessing }: any) => {
  const videoRef = useRef<HTMLVideoElement>(null);
  const canvasRef = useRef<HTMLCanvasElement>(null);
  const fileInputRef = useRef<HTMLInputElement>(null);
  const [stream, setStream] = useState<MediaStream | null>(null);

  useEffect(() => {
    navigator.mediaDevices.getUserMedia({ video: { facingMode: "environment" } })
      .then(s => {
        setStream(s);
        if (videoRef.current) videoRef.current.srcObject = s;
      })
      .catch(err => console.error("Camera access denied", err));

    return () => {
      if (stream) stream.getTracks().forEach(t => t.stop());
    };
  }, []);

  const capture = () => {
    if (videoRef.current && canvasRef.current) {
      const context = canvasRef.current.getContext('2d');
      canvasRef.current.width = videoRef.current.videoWidth;
      canvasRef.current.height = videoRef.current.videoHeight;
      context?.drawImage(videoRef.current, 0, 0);
      const data = canvasRef.current.toDataURL('image/jpeg', 0.8);
      onCapture(data.split(',')[1]);
    }
  };

  const handleFileUpload = async (e: React.ChangeEvent<HTMLInputElement>) => {
    const file = e.target.files?.[0];
    if (!file) return;
    try {
      const base64 = await readFileAsBase64(file);
      onCapture(base64); // Send to same handler
    } catch (err) {
      console.error(err);
      alert("Erro ao ler imagem");
    }
    if (fileInputRef.current) fileInputRef.current.value = '';
  };

  return (
    <div className="fixed inset-0 bg-black z-50 flex flex-col">
      <div className="relative flex-1 bg-black">
        <video ref={videoRef} autoPlay playsInline className="w-full h-full object-cover opacity-80" />
        <div className="absolute inset-0 flex items-center justify-center pointer-events-none">
          <div className="w-64 h-64 border-2 border-white/50 rounded-lg relative">
             <div className="absolute top-0 left-0 w-4 h-4 border-t-4 border-l-4 border-emerald-500 -mt-1 -ml-1"></div>
             <div className="absolute top-0 right-0 w-4 h-4 border-t-4 border-r-4 border-emerald-500 -mt-1 -mr-1"></div>
             <div className="absolute bottom-0 left-0 w-4 h-4 border-b-4 border-l-4 border-emerald-500 -mb-1 -ml-1"></div>
             <div className="absolute bottom-0 right-0 w-4 h-4 border-b-4 border-r-4 border-emerald-500 -mb-1 -mr-1"></div>
             <div className="absolute -bottom-8 w-full text-center text-white/70 text-xs font-medium">
               Escaneie produtos ou recibos
             </div>
          </div>
        </div>
        {isProcessing && (
           <div className="absolute inset-0 bg-black/60 flex flex-col items-center justify-center text-white z-10">
             <div className="animate-spin rounded-full h-10 w-10 border-b-2 border-white mb-4"></div>
             <p>Analisando Produtos...</p>
           </div>
        )}
      </div>
      
      <div className="bg-slate-900 p-6 flex justify-between items-center relative">
        <button onClick={onCancel} className="text-white p-2">
          <X className="w-6 h-6" />
        </button>

        {/* Capture Button */}
        <button onClick={capture} disabled={isProcessing} className="w-16 h-16 bg-white rounded-full border-4 border-slate-300 flex items-center justify-center active:scale-95 transition-transform z-10">
          <div className="w-12 h-12 bg-emerald-500 rounded-full"></div>
        </button>

        {/* Upload Button */}
        <div className="w-10">
          <input 
            ref={fileInputRef} 
            type="file" 
            accept="image/*" 
            className="hidden"
            onChange={handleFileUpload}
          />
          <button 
            onClick={() => fileInputRef.current?.click()} 
            disabled={isProcessing}
            className="text-white p-2 flex flex-col items-center gap-1 opacity-80 hover:opacity-100"
          >
            <ImageIcon className="w-6 h-6" />
            <span className="text-[9px]">Galeria</span>
          </button>
        </div>
      </div>
      <canvas ref={canvasRef} className="hidden" />
    </div>
  );
};

const ChecklistManager = ({ items, cartItems, onToggle, onImport, isProcessing }: any) => {
  const [inputMode, setInputMode] = useState<'text'|'file'>('text');
  const [textInput, setTextInput] = useState("");
  const fileInputRef = useRef<HTMLInputElement>(null);

  // Calculate stats
  const total = items.length;
  // Item is "missing" if it is NOT checked manually AND NOT found in the cart automatically
  const missingCount = items.filter((i:any) => !i.checked && !isItemInCart(i.text, cartItems)).length;

  // Expanded file handler to support PDF, Excel, Word, etc.
  const handleFileUpload = async (e: React.ChangeEvent<HTMLInputElement>) => {
    const file = e.target.files?.[0];
    if (!file) return;

    const extension = file.name.split('.').pop()?.toLowerCase() || '';
    
    try {
      if (['jpg', 'jpeg', 'png', 'webp', 'heic'].includes(extension) || file.type.startsWith('image/')) {
        const base64 = await readFileAsBase64(file);
        onImport(base64, file.type || 'image/jpeg');
      } 
      else if (extension === 'pdf' || file.type === 'application/pdf') {
        const base64 = await readFileAsBase64(file);
        onImport(base64, 'application/pdf');
      } 
      else if (['xlsx', 'xls', 'csv'].includes(extension)) {
        const arrayBuffer = await readFileAsArrayBuffer(file);
        const wb = XLSX.read(arrayBuffer, { type: 'array' });
        const ws = wb.Sheets[wb.SheetNames[0]];
        const csv = XLSX.utils.sheet_to_csv(ws);
        onImport(csv, 'text/plain');
      } 
      else if (['docx', 'doc'].includes(extension)) {
        const arrayBuffer = await readFileAsArrayBuffer(file);
        const result = await mammoth.extractRawText({ arrayBuffer });
        onImport(result.value, 'text/plain');
      } 
      else if (extension === 'txt') {
        const text = await readFileAsText(file);
        onImport(text, 'text/plain');
      } 
      else {
        alert("Formato não suportado. Use PDF, Excel, Word ou Imagem.");
      }
    } catch (err) {
      console.error("Erro na leitura do arquivo:", err);
      alert("Falha ao ler o arquivo. Verifique se não está corrompido.");
    }
    
    if (fileInputRef.current) fileInputRef.current.value = '';
  };

  return (
    <div className="space-y-4">
      {/* Import Section */}
      <div className="bg-white p-4 rounded-xl shadow-sm border border-slate-100">
        <h2 className="font-semibold text-slate-800 mb-3 flex items-center gap-2">
           <Upload className="w-4 h-4 text-emerald-600" />
           Importar Lista
        </h2>
        
        <div className="flex gap-2 mb-3">
          <button 
            onClick={() => setInputMode('text')} 
            className={`flex-1 py-2 text-xs font-medium rounded-lg transition-colors flex items-center justify-center gap-2 ${inputMode === 'text' ? 'bg-emerald-100 text-emerald-700' : 'bg-slate-100 text-slate-500'}`}
          >
            <FileType className="w-4 h-4" />
            Texto
          </button>
          <button 
             onClick={() => setInputMode('file')}
             className={`flex-1 py-2 text-xs font-medium rounded-lg transition-colors flex items-center justify-center gap-2 ${inputMode === 'file' ? 'bg-emerald-100 text-emerald-700' : 'bg-slate-100 text-slate-500'}`}
          >
            <FileUp className="w-4 h-4" />
            Arquivo / Foto
          </button>
        </div>

        {inputMode === 'text' ? (
          <div className="flex gap-2">
            <input 
              value={textInput}
              onChange={(e) => setTextInput(e.target.value)}
              placeholder="Ex: Leite, Pão, 2kg de Arroz..."
              className="flex-1 bg-slate-50 border border-slate-200 rounded-lg px-3 py-2 text-sm focus:outline-none focus:border-emerald-500"
            />
            <button 
              onClick={() => { if(textInput) onImport(textInput, 'text/plain'); setTextInput(""); }}
              disabled={isProcessing}
              className="bg-emerald-600 text-white rounded-lg px-4 flex items-center justify-center disabled:opacity-50"
            >
              {isProcessing ? <div className="w-4 h-4 border-2 border-white/30 border-t-white rounded-full animate-spin"/> : <Plus className="w-5 h-5" />}
            </button>
          </div>
        ) : (
          <div className="border-2 border-dashed border-slate-200 rounded-lg p-6 text-center hover:bg-slate-50 transition-colors cursor-pointer group" onClick={() => fileInputRef.current?.click()}>
            <input 
              ref={fileInputRef} 
              type="file" 
              accept="image/*,application/pdf,.csv,application/vnd.openxmlformats-officedocument.spreadsheetml.sheet, application/vnd.ms-excel,application/vnd.openxmlformats-officedocument.wordprocessingml.document,.doc,.txt" 
              className="hidden" 
              onChange={handleFileUpload} 
            />
            {isProcessing ? (
               <div className="flex flex-col items-center gap-2">
                 <div className="w-6 h-6 border-2 border-emerald-500 border-t-transparent rounded-full animate-spin"/>
                 <span className="text-xs text-slate-500">Processando arquivo...</span>
               </div>
            ) : (
              <div className="flex flex-col items-center gap-2 text-slate-400 group-hover:text-emerald-600 transition-colors">
                <div className="flex gap-2 mb-1">
                  <FileText className="w-6 h-6" />
                  <FileSpreadsheet className="w-6 h-6" />
                  <Camera className="w-6 h-6" />
                </div>
                <span className="text-xs font-medium">Toque para enviar PDF, Excel, Word ou Foto</span>
              </div>
            )}
          </div>
        )}
      </div>

      {/* Checklist Status Panel */}
      <div className="bg-gradient-to-r from-emerald-50 to-teal-50 p-4 rounded-xl border border-emerald-100 flex justify-between items-center">
        <div>
          <h3 className="text-sm font-bold text-emerald-800">Status da Lista</h3>
          <p className="text-xs text-emerald-600">Acompanhe seu progresso</p>
        </div>
        <div className="text-center bg-white/60 rounded-lg px-3 py-1 border border-emerald-100">
           <span className="block text-xl font-bold text-emerald-700 leading-none">{missingCount}</span>
           <span className="text-[9px] uppercase font-bold text-emerald-500">Faltam</span>
        </div>
      </div>

      <div className="bg-white rounded-xl shadow-sm border border-slate-100 overflow-hidden">
        <div className="bg-slate-50 px-4 py-2 border-b border-slate-100 flex justify-between items-center">
          <span className="text-xs font-semibold text-slate-500 uppercase">Itens da Lista</span>
          <span className="text-xs text-slate-400">{items.length - missingCount}/{items.length} Concluídos</span>
        </div>
        <div className="divide-y divide-slate-100">
          {items.length === 0 ? (
            <div className="p-8 text-center text-slate-400 text-sm">Nenhum item na lista.</div>
          ) : (
            items.map((item: any) => {
              const inCart = isItemInCart(item.text, cartItems);
              const isDone = item.checked || inCart;
              
              return (
                <div 
                  key={item.id} 
                  onClick={() => onToggle(item.id)}
                  className={`p-3 flex items-center gap-3 cursor-pointer transition-colors hover:bg-slate-50 ${isDone ? 'bg-slate-50/50' : ''}`}
                >
                  <div className={`w-5 h-5 rounded border flex items-center justify-center transition-colors flex-shrink-0 ${isDone ? 'bg-emerald-500 border-emerald-500' : 'border-slate-300'}`}>
                    {isDone && <Check className="w-3.5 h-3.5 text-white" />}
                  </div>
                  
                  <div className="flex-1 min-w-0">
                    <span className={`text-sm break-words ${isDone ? 'line-through text-slate-400' : 'text-slate-700'}`}>
                      {item.text}
                    </span>
                  </div>

                  {inCart && (
                    <div className="flex items-center gap-1 text-[10px] font-bold text-emerald-600 bg-emerald-50 px-2 py-1 rounded-full border border-emerald-100 flex-shrink-0">
                       <ShoppingCart className="w-3 h-3" />
                       <span>No Carrinho</span>
                    </div>
                  )}
                </div>
              );
            })
          )}
        </div>
      </div>
    </div>
  );
};

const ReportView = ({ budget, totalSpent, items, checklist, onClose }: any) => {
  const pendingItems = checklist.filter((i: any) => !i.checked && !isItemInCart(i.text, items));
  const reportRef = useRef<HTMLDivElement>(null);
  const [isGeneratingPdf, setIsGeneratingPdf] = useState(false);

  const downloadPDF = async () => {
    if (!reportRef.current) return;
    setIsGeneratingPdf(true);
    try {
        // Use a slightly lower scale if content is massive to prevent canvas crash, but 2 is usually fine.
        const canvas = await html2canvas(reportRef.current, { scale: 2, useCORS: true });
        const imgData = canvas.toDataURL('image/png');
        
        const pdf = new jsPDF('p', 'mm', 'a4');
        const pdfWidth = pdf.internal.pageSize.getWidth(); // 210
        const pdfHeight = pdf.internal.pageSize.getHeight(); // 297
        
        const imgProps = pdf.getImageProperties(imgData);
        const pdfImgHeight = (imgProps.height * pdfWidth) / imgProps.width;
        
        let heightLeft = pdfImgHeight;
        let position = 0;

        // Add first page
        pdf.addImage(imgData, 'PNG', 0, position, pdfWidth, pdfImgHeight);
        heightLeft -= pdfHeight;

        // Add subsequent pages if content overflows
        while (heightLeft > 0) {
          position = heightLeft - pdfImgHeight; // Effectively subtracts pdfHeight from previous position
          pdf.addPage();
          pdf.addImage(imgData, 'PNG', 0, position, pdfWidth, pdfImgHeight);
          heightLeft -= pdfHeight;
        }

        pdf.save(`MarketMaster-Relatorio-${new Date().toLocaleDateString('pt-BR').replace(/\//g, '-')}.pdf`);
    } catch (err) {
        console.error("PDF generation failed", err);
        alert("Erro ao gerar PDF");
    } finally {
        setIsGeneratingPdf(false);
    }
  };

  return (
    <div className="fixed inset-0 bg-white z-50 overflow-y-auto">
      <div className="p-6 max-w-2xl mx-auto min-h-screen bg-white" ref={reportRef}>
        <div className="flex justify-between items-start mb-8 no-print" data-html2canvas-ignore>
          <h2 className="text-2xl font-bold text-slate-800">Relatório de Compras</h2>
          <div className="flex gap-2">
            <button 
              onClick={downloadPDF} 
              disabled={isGeneratingPdf}
              className="px-4 py-2 bg-emerald-600 text-white rounded-lg hover:bg-emerald-700 flex items-center gap-2 text-sm font-medium transition-colors disabled:opacity-50"
            >
              {isGeneratingPdf ? (
                <>
                  <div className="w-4 h-4 border-2 border-white/50 border-t-white rounded-full animate-spin"></div>
                  Gerando...
                </>
              ) : (
                <>
                  <Download className="w-4 h-4" />
                  Salvar PDF
                </>
              )}
            </button>
            <button onClick={onClose} className="p-2 bg-slate-100 text-slate-600 rounded-lg hover:bg-slate-200">
              <X className="w-5 h-5" />
            </button>
          </div>
        </div>

        {/* --- Print Content --- */}
        <div className="space-y-8">
          <div className="text-center border-b border-slate-200 pb-6">
            <h1 className="text-3xl font-bold text-slate-900 mb-2">MarketMaster AI</h1>
            <p className="text-slate-500">{new Date().toLocaleDateString('pt-BR', { weekday: 'long', year: 'numeric', month: 'long', day: 'numeric' })}</p>
          </div>

          <div className="grid grid-cols-3 gap-4">
            <div className="bg-slate-50 p-4 rounded-lg border border-slate-100 text-center">
              <div className="text-xs text-slate-500 uppercase font-semibold mb-1">Orçamento</div>
              <div className="text-xl font-bold text-slate-800">{formatCurrency(budget)}</div>
            </div>
            <div className="bg-emerald-50 p-4 rounded-lg border border-emerald-100 text-center">
              <div className="text-xs text-emerald-600 uppercase font-semibold mb-1">Total Gasto</div>
              <div className="text-xl font-bold text-emerald-700">{formatCurrency(totalSpent)}</div>
            </div>
            <div className={`p-4 rounded-lg border text-center ${budget - totalSpent < 0 ? 'bg-red-50 border-red-100' : 'bg-slate-50 border-slate-100'}`}>
              <div className={`text-xs uppercase font-semibold mb-1 ${budget - totalSpent < 0 ? 'text-red-600' : 'text-slate-500'}`}>Saldo</div>
              <div className={`text-xl font-bold ${budget - totalSpent < 0 ? 'text-red-600' : 'text-slate-800'}`}>{formatCurrency(budget - totalSpent)}</div>
            </div>
          </div>

          <div>
            <h3 className="font-bold text-lg text-slate-800 mb-4 border-l-4 border-emerald-500 pl-3">Itens Comprados</h3>
            <table className="w-full text-sm">
              <thead className="bg-slate-100 text-slate-500">
                <tr>
                  <th className="px-4 py-2 text-left rounded-l-lg">Produto</th>
                  <th className="px-2 py-2 text-center">Qtd</th>
                  <th className="px-4 py-2 text-right">Vl. Unit.</th>
                  <th className="px-4 py-2 text-right rounded-r-lg">Total</th>
                </tr>
              </thead>
              <tbody className="divide-y divide-slate-100">
                {items.map((item: any) => (
                  <tr key={item.id}>
                    <td className="px-4 py-3">
                      <div className="font-medium text-slate-800">{item.name}</div>
                      <div className="text-xs text-slate-400">{item.brand} ({item.measure_amount}{item.unit_measure})</div>
                    </td>
                    <td className="px-2 py-3 text-center text-slate-600">{item.quantity}</td>
                    <td className="px-4 py-3 text-right text-slate-500">{formatCurrency(item.price)}</td>
                    <td className="px-4 py-3 text-right font-medium text-slate-800">{formatCurrency(item.price * item.quantity)}</td>
                  </tr>
                ))}
              </tbody>
              <tfoot className="border-t border-slate-200">
                <tr>
                  <td colSpan={3} className="px-4 py-3 text-right font-bold text-slate-600">Total Geral</td>
                  <td className="px-4 py-3 text-right font-bold text-emerald-600">{formatCurrency(totalSpent)}</td>
                </tr>
              </tfoot>
            </table>
          </div>

          {pendingItems.length > 0 && (
            <div>
              <h3 className="font-bold text-lg text-slate-800 mb-4 border-l-4 border-red-400 pl-3">Itens Pendentes</h3>
              <ul className="list-disc pl-5 space-y-1 text-slate-600">
                {pendingItems.map((item: any) => (
                  <li key={item.id}>{item.text}</li>
                ))}
              </ul>
            </div>
          )}

          <div className="pt-10 text-center text-xs text-slate-400">
             Gerado via MarketMaster AI - Seu Assistente Inteligente
          </div>
        </div>
      </div>
    </div>
  );
};

const root = createRoot(document.getElementById("root")!);
root.render(<App />);