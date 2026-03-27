import { useState, useRef, ChangeEvent, DragEvent } from 'react';
import { parsePhoneNumberFromString, CountryCode } from 'libphonenumber-js';
import * as XLSX from 'xlsx';
import { 
  MessageSquare, 
  Copy, 
  ExternalLink, 
  Trash2, 
  CheckCircle2, 
  AlertCircle,
  Phone,
  Search,
  Settings2,
  Upload,
  FileText
} from 'lucide-react';
import { motion, AnimatePresence } from 'motion/react';
import { cn } from './lib/utils';

interface PhoneResult {
  id: string;
  original: string;
  formatted: string;
  e164: string;
  isValid: boolean;
  country?: string;
  type?: string;
}

export default function App() {
  const [input, setInput] = useState('');
  const [defaultCountry, setDefaultCountry] = useState<CountryCode>('US');
  const [results, setResults] = useState<PhoneResult[]>([]);
  const [copiedId, setCopiedId] = useState<string | null>(null);
  const [isDragging, setIsDragging] = useState(false);
  const fileInputRef = useRef<HTMLInputElement>(null);

  const processNumbers = (textToProcess?: string) => {
    const source = textToProcess || input;
    const lines = source.split(/[\n,;]+/).map(l => l.trim()).filter(Boolean);
    const newResults: PhoneResult[] = lines.map((line, index) => {
      const phoneNumber = parsePhoneNumberFromString(line, defaultCountry);
      
      if (phoneNumber) {
        return {
          id: `${Date.now()}-${index}-${Math.random().toString(36).substr(2, 9)}`,
          original: line,
          formatted: phoneNumber.formatInternational(),
          e164: phoneNumber.format('E.164'),
          isValid: phoneNumber.isValid(),
          country: phoneNumber.country,
          type: phoneNumber.getType() || 'unknown'
        };
      }

      return {
        id: `${Date.now()}-${index}-${Math.random().toString(36).substr(2, 9)}`,
        original: line,
        formatted: line,
        e164: line.replace(/\D/g, ''),
        isValid: false,
      };
    });

    setResults(prev => [...newResults, ...prev].slice(0, 1000)); // Increased limit for Excel files
    if (!textToProcess) setInput('');
  };

  const handleFile = (file: File) => {
    const isExcel = file.name.endsWith('.xlsx') || file.name.endsWith('.xls');
    const reader = new FileReader();

    reader.onload = (event) => {
      if (isExcel) {
        const data = new Uint8Array(event.target?.result as ArrayBuffer);
        const workbook = XLSX.read(data, { type: 'array' });
        let allText = '';
        
        workbook.SheetNames.forEach(sheetName => {
          const worksheet = workbook.Sheets[sheetName];
          const jsonData = XLSX.utils.sheet_to_json(worksheet, { header: 1 }) as any[][];
          jsonData.forEach(row => {
            row.forEach(cell => {
              if (cell !== null && cell !== undefined) {
                allText += String(cell) + '\n';
              }
            });
          });
        });
        processNumbers(allText);
      } else {
        const text = event.target?.result as string;
        processNumbers(text);
      }
    };

    if (isExcel) {
      reader.readAsArrayBuffer(file);
    } else {
      reader.readAsText(file);
    }
  };

  const handleFileUpload = (e: ChangeEvent<HTMLInputElement>) => {
    const file = e.target.files?.[0];
    if (file) {
      handleFile(file);
    }
    if (fileInputRef.current) fileInputRef.current.value = '';
  };

  const handleDragOver = (e: DragEvent) => {
    e.preventDefault();
    setIsDragging(true);
  };

  const handleDragLeave = () => {
    setIsDragging(false);
  };

  const handleDrop = (e: DragEvent) => {
    e.preventDefault();
    setIsDragging(false);
    const file = e.dataTransfer.files?.[0];
    if (file) {
      handleFile(file);
    }
  };

  const copyToClipboard = (text: string, id: string) => {
    navigator.clipboard.writeText(text);
    setCopiedId(id);
    setTimeout(() => setCopiedId(null), 2000);
  };

  const openWhatsApp = (e164: string) => {
    const cleanNumber = e164.replace('+', '');
    window.open(`https://wa.me/${cleanNumber}`, '_blank');
  };

  const clearResults = () => setResults([]);

  return (
    <div className="min-h-screen bg-[#f5f5f5] text-[#1a1a1a] font-sans selection:bg-blue-100">
      <div className="max-w-4xl mx-auto px-6 py-12">
        {/* Header */}
        <header className="mb-12 flex items-end justify-between">
          <div>
            <h1 className="text-4xl font-light tracking-tight mb-2">WhatsApp Linker</h1>
            <p className="text-gray-500 text-sm">Bulk format numbers and generate direct chat links.</p>
          </div>
          <div className="flex items-center gap-2 text-xs font-medium uppercase tracking-widest text-gray-400">
            <Settings2 size={14} />
            <span>v1.2.0</span>
          </div>
        </header>

        {/* Input Section */}
        <section className="bg-white rounded-[24px] p-8 shadow-sm border border-black/5 mb-8">
          <div className="flex flex-col gap-4">
            <div className="flex items-center justify-between mb-2">
              <label className="text-xs font-semibold uppercase tracking-wider text-gray-500">
                Input Numbers
              </label>
              <div className="flex items-center gap-2">
                <span className="text-xs text-gray-400">Default Country:</span>
                <select 
                  value={defaultCountry}
                  onChange={(e) => setDefaultCountry(e.target.value as CountryCode)}
                  className="text-xs bg-transparent border-none focus:ring-0 font-medium cursor-pointer hover:text-blue-600 transition-colors"
                >
                  <option value="US">United States (+1)</option>
                  <option value="GB">United Kingdom (+44)</option>
                  <option value="IN">India (+91)</option>
                  <option value="BR">Brazil (+55)</option>
                  <option value="NG">Nigeria (+234)</option>
                  <option value="ID">Indonesia (+62)</option>
                  <option value="PK">Pakistan (+92)</option>
                  <option value="BD">Bangladesh (+880)</option>
                  <option value="MX">Mexico (+52)</option>
                  <option value="PH">Philippines (+63)</option>
                  <option value="VN">Vietnam (+84)</option>
                  <option value="TR">Turkey (+90)</option>
                  <option value="DE">Germany (+49)</option>
                  <option value="FR">France (+33)</option>
                  <option value="ES">Spain (+34)</option>
                  <option value="IT">Italy (+39)</option>
                </select>
              </div>
            </div>
            
            <div 
              className={cn(
                "relative transition-all duration-200",
                isDragging && "scale-[1.01]"
              )}
              onDragOver={handleDragOver}
              onDragLeave={handleDragLeave}
              onDrop={handleDrop}
            >
              <textarea
                value={input}
                onChange={(e) => setInput(e.target.value)}
                placeholder="Paste numbers here (one per line, or separated by commas)..."
                className="w-full h-32 p-4 rounded-xl border border-black/10 focus:border-blue-500 focus:ring-1 focus:ring-blue-500 outline-none transition-all resize-none font-mono text-sm"
              />
              
              {isDragging && (
                <div className="absolute inset-0 bg-blue-50/90 border-2 border-dashed border-blue-400 rounded-xl flex flex-col items-center justify-center text-blue-600 z-10 pointer-events-none">
                  <Upload className="mb-2 animate-bounce" size={32} />
                  <p className="font-medium">Drop file to import numbers</p>
                  <p className="text-xs opacity-70">Supports .txt, .csv, and .xlsx</p>
                </div>
              )}
            </div>
            
            <div className="flex flex-wrap justify-between items-center gap-4">
              <div className="flex items-center gap-3">
                <input 
                  type="file" 
                  ref={fileInputRef}
                  onChange={handleFileUpload}
                  accept=".txt,.csv,.xlsx,.xls"
                  className="hidden"
                />
                <button
                  onClick={() => fileInputRef.current?.click()}
                  className="text-xs flex items-center gap-2 px-4 py-2 rounded-full border border-black/10 hover:bg-gray-50 transition-colors text-gray-600 font-medium"
                >
                  <FileText size={14} />
                  Upload .txt / .csv / .xlsx
                </button>
                <p className="text-[10px] text-gray-400 italic hidden sm:block">
                  Drag & drop files directly onto the box
                </p>
              </div>
              
              <button
                onClick={() => processNumbers()}
                disabled={!input.trim()}
                className="bg-[#1a1a1a] text-white px-8 py-3 rounded-full font-medium hover:bg-blue-600 transition-all disabled:opacity-50 disabled:cursor-not-allowed flex items-center gap-2 shadow-sm"
              >
                <Search size={18} />
                Generate Links
              </button>
            </div>
          </div>
        </section>

        {/* Results Section */}
        <div className="flex items-center justify-between mb-6">
          <h2 className="text-xl font-medium">Generated Links ({results.length})</h2>
          {results.length > 0 && (
            <button 
              onClick={clearResults}
              className="text-xs text-red-500 hover:text-red-600 flex items-center gap-1 transition-colors"
            >
              <Trash2 size={14} />
              Clear All
            </button>
          )}
        </div>

        <div className="grid gap-4">
          <AnimatePresence mode="popLayout">
            {results.length === 0 ? (
              <motion.div 
                initial={{ opacity: 0 }}
                animate={{ opacity: 1 }}
                className="text-center py-20 bg-white/50 rounded-[24px] border border-dashed border-black/10"
              >
                <Phone className="mx-auto mb-4 text-gray-300" size={48} />
                <p className="text-gray-400">No numbers processed yet.</p>
              </motion.div>
            ) : (
              results.map((result) => (
                <motion.div
                  key={result.id}
                  layout
                  initial={{ opacity: 0, y: 20 }}
                  animate={{ opacity: 1, y: 0 }}
                  exit={{ opacity: 0, scale: 0.95 }}
                  className="bg-white p-5 rounded-2xl shadow-sm border border-black/5 flex items-center justify-between group hover:border-blue-200 transition-all"
                >
                  <div className="flex items-center gap-4">
                    <div className={cn(
                      "w-10 h-10 rounded-full flex items-center justify-center",
                      result.isValid ? "bg-green-50 text-green-600" : "bg-red-50 text-red-600"
                    )}>
                      {result.isValid ? <CheckCircle2 size={20} /> : <AlertCircle size={20} />}
                    </div>
                    <div>
                      <div className="flex items-center gap-2">
                        <span className="font-mono font-medium">{result.formatted}</span>
                        {result.country && (
                          <span className="text-[10px] bg-gray-100 px-1.5 py-0.5 rounded uppercase font-bold text-gray-500">
                            {result.country}
                          </span>
                        )}
                      </div>
                      <p className="text-xs text-gray-400 mt-0.5">
                        {result.isValid ? `Valid ${result.type} number` : 'Invalid format'}
                      </p>
                    </div>
                  </div>

                  <div className="flex items-center gap-2">
                    <button
                      onClick={() => copyToClipboard(`https://wa.me/${result.e164.replace('+', '')}`, result.id)}
                      className="p-2.5 rounded-full hover:bg-gray-100 text-gray-500 transition-colors relative"
                      title="Copy Link"
                    >
                      {copiedId === result.id ? <CheckCircle2 size={18} className="text-green-500" /> : <Copy size={18} />}
                    </button>
                    <button
                      onClick={() => openWhatsApp(result.e164)}
                      className="bg-[#25D366] text-white px-5 py-2.5 rounded-full font-medium hover:bg-[#128C7E] transition-all flex items-center gap-2 shadow-sm"
                    >
                      <MessageSquare size={18} />
                      <span className="hidden sm:inline">Chat</span>
                      <ExternalLink size={14} className="opacity-50" />
                    </button>
                  </div>
                </motion.div>
              ))
            )}
          </AnimatePresence>
        </div>

        {/* Footer Info */}
        <footer className="mt-20 pt-8 border-t border-black/5 text-center">
          <div className="flex justify-center gap-8 mb-4">
            <div className="text-center">
              <p className="text-2xl font-light">100%</p>
              <p className="text-[10px] uppercase tracking-widest text-gray-400">Private</p>
            </div>
            <div className="text-center">
              <p className="text-2xl font-light">Bulk</p>
              <p className="text-[10px] uppercase tracking-widest text-gray-400">Processing</p>
            </div>
            <div className="text-center">
              <p className="text-2xl font-light">Global</p>
              <p className="text-[10px] uppercase tracking-widest text-gray-400">Support</p>
            </div>
          </div>
          <p className="text-xs text-gray-400 max-w-md mx-auto leading-relaxed">
            This tool formats numbers to E.164 standard and generates official WhatsApp links. 
            It does not store your data or contact WhatsApp servers directly.
          </p>
        </footer>
      </div>
    </div>
  );
}
