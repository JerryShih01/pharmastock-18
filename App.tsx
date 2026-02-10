import React, { useState, useEffect, useMemo, useRef } from 'react';
import { 
  Search, Upload, RefreshCw, Database, Info, FileText, 
  FileSpreadsheet, Loader2, AlertCircle, Check, Settings2, 
  MapPin, Pill, Archive, Box 
} from 'lucide-react';
import * as XLSX from 'xlsx';

// ==========================================
// 1. Types Definitions
// ==========================================
export interface DrugData {
  id: string;
  hospitalCode: string;
  drugName: string;
  firstDayArea: string;
  udArea: string;
  stockArea: string;
}

export interface ColumnMapping {
  hospitalCode: string;
  drugName: string;
  firstDayArea: string;
  udArea: string;
  stockArea: string;
}

// ==========================================
// 2. Excel Utility Functions
// ==========================================
const DEFAULT_COLUMN_MAPPING = {
  hospitalCode: ['院內碼', 'code', 'id', '料號', 'drug_code', 'hospital_code'],
  drugName: ['藥品名稱', 'name', 'drug_name', '品名', '商品名', '中文名', '英文名'],
  firstDayArea: ['首日', '首日區', 'first_day', 'daily', 'fd'],
  udArea: ['ud', 'ud區', 'unit_dose', 'single_dose'],
  stockArea: ['庫存', '庫存區', 'stock', 'store', 'inventory'],
};

interface RawExcelData {
  headers: string[];
  rows: any[];
}

const readExcelFile = (file: File): Promise<RawExcelData> => {
  return new Promise((resolve, reject) => {
    const reader = new FileReader();

    reader.onload = (e) => {
      try {
        const data = e.target?.result;
        if (!data) throw new Error('讀取失敗');

        const workbook = XLSX.read(data, { type: 'binary' });
        const sheetName = workbook.SheetNames[0];
        const sheet = workbook.Sheets[sheetName];
        
        // Use defval to ensure we handle empty cells gracefully
        const jsonData = XLSX.utils.sheet_to_json<Record<string, any>>(sheet, { defval: "" });

        if (jsonData.length === 0) throw new Error('Excel 檔案為空');

        // Get headers from the first row keys
        const headers = Object.keys(jsonData[0]);
        resolve({ headers, rows: jsonData });
      } catch (error) {
        console.error(error);
        reject(new Error('解析 Excel 失敗，請確認檔案格式'));
      }
    };
    reader.onerror = () => reject(new Error('讀取檔案失敗'));
    reader.readAsBinaryString(file);
  });
};

const getSuggestedMapping = (headers: string[]): ColumnMapping => {
  const findMatch = (candidates: string[]) => 
    headers.find(h => candidates.some(c => h.toLowerCase().includes(c.toLowerCase()))) || '';

  const findBestMatch = (candidates: string[]) => {
    // 1. Exact match
    const exact = headers.find(h => candidates.includes(h));
    if (exact) return exact;
    // 2. Contains match
    return findMatch(candidates);
  };

  return {
    hospitalCode: findBestMatch(DEFAULT_COLUMN_MAPPING.hospitalCode),
    drugName: findBestMatch(DEFAULT_COLUMN_MAPPING.drugName),
    firstDayArea: findBestMatch(DEFAULT_COLUMN_MAPPING.firstDayArea),
    udArea: findBestMatch(DEFAULT_COLUMN_MAPPING.udArea),
    stockArea: findBestMatch(DEFAULT_COLUMN_MAPPING.stockArea),
  };
};

const processExcelData = (rows: any[], mapping: ColumnMapping): DrugData[] => {
  return rows.map((row, index) => {
    // Helper to safely get value as string, handling numbers/nulls
    const getValue = (key: string) => {
      if (!key) return '';
      const val = row[key];
      if (val === undefined || val === null) return '';
      return String(val).trim();
    };

    return {
      id: `${Date.now()}-${index}`,
      hospitalCode: getValue(mapping.hospitalCode),
      drugName: getValue(mapping.drugName),
      firstDayArea: getValue(mapping.firstDayArea) || '-',
      udArea: getValue(mapping.udArea) || '-',
      stockArea: getValue(mapping.stockArea) || '-',
    };
  }).filter(item => item.hospitalCode || item.drugName); // Filter out empty rows
};

// ==========================================
// 3. Component: FileUpload
// ==========================================
interface FileUploadProps {
  onDataLoaded: (data: DrugData[], fileName: string) => void;
  isOpen: boolean;
  onClose: () => void;
}

const FileUpload: React.FC<FileUploadProps> = ({ onDataLoaded, isOpen, onClose }) => {
  const fileInputRef = useRef<HTMLInputElement>(null);
  const [step, setStep] = useState<'upload' | 'mapping'>('upload');
  const [isDragging, setIsDragging] = useState(false);
  const [isLoading, setIsLoading] = useState(false);
  const [error, setError] = useState<string | null>(null);
  
  // Data state
  const [file, setFile] = useState<File | null>(null);
  const [headers, setHeaders] = useState<string[]>([]);
  const [rows, setRows] = useState<any[]>([]);
  const [mapping, setMapping] = useState<ColumnMapping>({
    hospitalCode: '',
    drugName: '',
    firstDayArea: '',
    udArea: '',
    stockArea: ''
  });

  if (!isOpen) return null;

  const resetState = () => {
    setStep('upload');
    setFile(null);
    setHeaders([]);
    setRows([]);
    setError(null);
    setIsLoading(false);
  };

  const handleClose = () => {
    resetState();
    onClose();
  };

  const handleFile = async (selectedFile: File) => {
    setIsLoading(true);
    setError(null);
    
    // Check extension
    const validTypes = ['application/vnd.openxmlformats-officedocument.spreadsheetml.sheet', 'application/vnd.ms-excel'];
    if (!validTypes.includes(selectedFile.type) && !selectedFile.name.endsWith('.xlsx') && !selectedFile.name.endsWith('.xls')) {
      setError('請上傳有效的 Excel 檔案 (.xlsx, .xls)');
      setIsLoading(false);
      return;
    }

    try {
      const { headers: rawHeaders, rows: rawRows } = await readExcelFile(selectedFile);
      setFile(selectedFile);
      setHeaders(rawHeaders);
      setRows(rawRows);
      setMapping(getSuggestedMapping(rawHeaders));
      setStep('mapping');
    } catch (err: any) {
      setError(err.message || '讀取檔案失敗');
    } finally {
      setIsLoading(false);
      // Reset input value to allow re-selection
      if (fileInputRef.current) {
        fileInputRef.current.value = '';
      }
    }
  };

  const handleConfirm = () => {
    if (!file) return;
    
    // Validate required fields
    if (!mapping.hospitalCode && !mapping.drugName) {
      setError('請至少選擇「院內碼」或「藥品名稱」其中一個欄位');
      return;
    }

    const processedData = processExcelData(rows, mapping);
    onDataLoaded(processedData, file.name);
    handleClose();
  };

  const onDragOver = (e: React.DragEvent) => {
    e.preventDefault();
    setIsDragging(true);
  };

  const onDragLeave = (e: React.DragEvent) => {
    e.preventDefault();
    setIsDragging(false);
  };

  const onDrop = (e: React.DragEvent) => {
    e.preventDefault();
    setIsDragging(false);
    if (e.dataTransfer.files && e.dataTransfer.files[0]) {
      handleFile(e.dataTransfer.files[0]);
    }
  };

  const MappingSelect = ({ label, valueKey, required = false }: { label: string, valueKey: keyof ColumnMapping, required?: boolean }) => (
    <div className="mb-4">
      <label className="block text-sm font-medium text-gray-700 mb-1">
        {label} {required && <span className="text-red-500">*</span>}
      </label>
      <select
        value={mapping[valueKey]}
        onChange={(e) => setMapping(prev => ({ ...prev, [valueKey]: e.target.value }))}
        className="block w-full rounded-lg border-gray-300 bg-gray-50 border p-2.5 text-sm focus:border-primary-500 focus:ring-primary-500"
      >
        <option value="">(不匯入)</option>
        {headers.map(h => (
          <option key={h} value={h}>{h}</option>
        ))}
      </select>
    </div>
  );

  return (
    <div className="fixed inset-0 z-50 flex items-center justify-center p-4 bg-black/50 backdrop-blur-sm animate-in fade-in duration-200">
      <div className="bg-white rounded-2xl shadow-xl w-full max-w-lg overflow-hidden flex flex-col max-h-[90vh]">
        {/* Header */}
        <div className="p-6 border-b border-gray-100 flex justify-between items-center bg-gray-50/50">
          <h2 className="text-xl font-bold text-gray-800 flex items-center gap-2">
            {step === 'upload' ? (
              <>
                <FileSpreadsheet className="w-6 h-6 text-green-600" />
                匯入藥品資料
              </>
            ) : (
              <>
                <Settings2 className="w-6 h-6 text-primary-600" />
                設定欄位對應
              </>
            )}
          </h2>
          <button 
            onClick={handleClose}
            className="text-gray-400 hover:text-gray-600 transition-colors p-1 rounded-full hover:bg-gray-100"
          >
            ✕
          </button>
        </div>
        
        <div className="p-6 overflow-y-auto">
          {step === 'upload' ? (
            <div 
              className={`
                relative border-2 border-dashed rounded-xl p-8 flex flex-col items-center justify-center text-center transition-all cursor-pointer group
                ${isDragging ? 'border-primary-500 bg-primary-50' : 'border-gray-200 hover:border-primary-400 hover:bg-gray-50'}
                ${isLoading ? 'pointer-events-none opacity-50' : ''}
              `}
              onDragOver={onDragOver}
              onDragLeave={onDragLeave}
              onDrop={onDrop}
              onClick={() => fileInputRef.current?.click()}
            >
              <input 
                type="file" 
                ref={fileInputRef} 
                className="hidden" 
                accept=".xlsx,.xls" 
                onChange={(e) => e.target.files?.[0] && handleFile(e.target.files[0])}
              />
              
              <div className="bg-green-100 p-4 rounded-full mb-4 group-hover:scale-110 transition-transform duration-300">
                <Upload className="w-8 h-8 text-green-600" />
              </div>
              
              <h3 className="text-lg font-semibold text-gray-700 mb-1">
                點擊或拖曳檔案至此
              </h3>
              <p className="text-sm text-gray-500 mb-4">
                支援 .xlsx 或 .xls 格式
              </p>

              <div className="text-xs text-gray-400 bg-gray-50 px-3 py-2 rounded border border-gray-100">
                建議欄位：院內碼、藥品名稱、首日、UD、庫存
              </div>
            </div>
          ) : (
            <div className="space-y-1">
              <div className="bg-blue-50 text-blue-800 p-3 rounded-lg text-sm mb-4 flex items-start gap-2">
                <AlertCircle className="w-4 h-4 mt-0.5 shrink-0" />
                請確認 Excel 欄位與系統欄位的對應關係，以確保資料正確顯示。
              </div>

              <div className="grid grid-cols-1 md:grid-cols-2 gap-4">
                <div className="md:col-span-2">
                   <h3 className="text-xs font-bold text-gray-400 uppercase tracking-wider mb-2">主要識別</h3>
                   <MappingSelect label="院內碼 (ID)" valueKey="hospitalCode" required />
                   <MappingSelect label="藥品名稱" valueKey="drugName" required />
                </div>
                
                <div className="md:col-span-2 border-t border-gray-100 pt-2">
                   <h3 className="text-xs font-bold text-gray-400 uppercase tracking-wider mb-2">儲位資訊</h3>
                   <MappingSelect label="首日區" valueKey="firstDayArea" />
                   <MappingSelect label="UD區" valueKey="udArea" />
                   <MappingSelect label="庫存區" valueKey="stockArea" />
                </div>
              </div>
            </div>
          )}

          {isLoading && step === 'upload' && (
            <div className="mt-4 flex items-center justify-center text-primary-600 gap-2">
              <Loader2 className="w-5 h-5 animate-spin" />
              <span className="text-sm font-medium">正在分析檔案...</span>
            </div>
          )}

          {error && (
            <div className="mt-4 p-3 bg-red-50 text-red-600 rounded-lg flex items-start gap-2 text-sm animate-in slide-in-from-top-1">
              <AlertCircle className="w-5 h-5 shrink-0 mt-0.5" />
              <span>{error}</span>
            </div>
          )}
        </div>
        
        {step === 'mapping' && (
          <div className="p-4 bg-gray-50 border-t border-gray-100 flex justify-end gap-3">
             <button
              onClick={resetState}
              className="px-4 py-2 text-gray-600 hover:text-gray-800 hover:bg-gray-200 rounded-lg text-sm font-medium transition-colors"
            >
              重新上傳
            </button>
            <button
              onClick={handleConfirm}
              className="px-6 py-2 bg-primary-600 hover:bg-primary-700 text-white rounded-lg text-sm font-medium transition-colors flex items-center gap-2 shadow-sm"
            >
              <Check className="w-4 h-4" />
              確認匯入
            </button>
          </div>
        )}
      </div>
    </div>
  );
};

// ==========================================
// 4. Component: DrugList
// ==========================================
interface DrugListProps {
  data: DrugData[];
  searchTerm: string;
}

const LocationRow: React.FC<{ 
  label: string; 
  value: string; 
  icon: React.ReactNode; 
  bgColor: string; 
  textColor: string;
}> = ({ label, value, icon, bgColor, textColor }) => {
  const hasValue = value && value !== '-' && value !== '';
  
  return (
    <div className="flex items-center justify-between group/row">
      <div className="flex items-center gap-2 text-sm text-gray-500">
        {icon}
        <span>{label}</span>
      </div>
      <div className={`
        text-sm font-semibold px-3 py-1 rounded-full border border-transparent transition-all
        ${hasValue ? `${bgColor} ${textColor}` : 'bg-gray-50 text-gray-400'}
      `}>
        {hasValue ? value : '無'}
      </div>
    </div>
  );
};

const DrugList: React.FC<DrugListProps> = ({ data, searchTerm }) => {
  if (data.length === 0) {
    if (searchTerm) {
      return (
        <div className="text-center py-20 px-4">
          <div className="bg-gray-100 rounded-full w-20 h-20 flex items-center justify-center mx-auto mb-4">
            <Pill className="w-10 h-10 text-gray-400" />
          </div>
          <h3 className="text-lg font-semibold text-gray-700">找不到相關藥品</h3>
          <p className="text-gray-500 mt-1">請嘗試使用不同的關鍵字或院內碼搜尋</p>
        </div>
      );
    }
    return (
      <div className="text-center py-20 px-4">
        <div className="bg-blue-50 rounded-full w-20 h-20 flex items-center justify-center mx-auto mb-4">
          <Archive className="w-10 h-10 text-primary-400" />
        </div>
        <h3 className="text-lg font-semibold text-gray-700">尚未匯入資料</h3>
        <p className="text-gray-500 mt-1">請點擊右上角按鈕匯入 Excel 儲位表</p>
      </div>
    );
  }

  return (
    <div className="grid gap-4 md:grid-cols-2 lg:grid-cols-3 xl:grid-cols-4 pb-20">
      {data.map((drug) => (
        <div 
          key={drug.id} 
          className="bg-white rounded-xl shadow-sm border border-gray-200 hover:shadow-md hover:border-primary-200 transition-all duration-200 group flex flex-col overflow-hidden"
        >
          {/* Header Card */}
          <div className="p-4 border-b border-gray-100 bg-gradient-to-r from-white to-gray-50/50">
            <div className="flex items-start justify-between gap-2">
              <span className="inline-block px-2 py-1 text-xs font-mono font-medium text-gray-500 bg-gray-100 rounded">
                {drug.hospitalCode}
              </span>
            </div>
            <h3 className="mt-2 text-base font-bold text-gray-800 line-clamp-2 leading-snug group-hover:text-primary-600 transition-colors">
              {drug.drugName}
            </h3>
          </div>

          {/* Body */}
          <div className="p-4 flex-1 flex flex-col gap-3">
            <LocationRow 
              label="首日區" 
              value={drug.firstDayArea} 
              icon={<MapPin className="w-4 h-4 text-orange-500" />} 
              bgColor="bg-orange-50"
              textColor="text-orange-700"
            />
            <LocationRow 
              label="UD區" 
              value={drug.udArea} 
              icon={<Pill className="w-4 h-4 text-purple-500" />} 
              bgColor="bg-purple-50"
              textColor="text-purple-700"
            />
            <LocationRow 
              label="庫存區" 
              value={drug.stockArea} 
              icon={<Box className="w-4 h-4 text-blue-500" />} 
              bgColor="bg-blue-50"
              textColor="text-blue-700"
            />
          </div>
        </div>
      ))}
    </div>
  );
};

// ==========================================
// 5. Main App Component
// ==========================================
const LOCAL_STORAGE_KEY = 'pharmalocate_data_v1';
const LOCAL_STORAGE_META_KEY = 'pharmalocate_meta_v1';

function App() {
  const [drugs, setDrugs] = useState<DrugData[]>([]);
  const [searchTerm, setSearchTerm] = useState('');
  const [isUploadOpen, setIsUploadOpen] = useState(false);
  const [lastUpdated, setLastUpdated] = useState<string | null>(null);
  const [fileName, setFileName] = useState<string | null>(null);

  // Load from local storage on mount
  useEffect(() => {
    const savedData = localStorage.getItem(LOCAL_STORAGE_KEY);
    const savedMeta = localStorage.getItem(LOCAL_STORAGE_META_KEY);
    
    if (savedData) {
      try {
        setDrugs(JSON.parse(savedData));
      } catch (e) {
        console.error("Failed to parse saved data");
      }
    }

    if (savedMeta) {
      try {
        const meta = JSON.parse(savedMeta);
        setLastUpdated(meta.date);
        setFileName(meta.fileName);
      } catch (e) {
        console.error("Failed to parse meta");
      }
    }
  }, []);

  const handleDataLoaded = (data: DrugData[], name: string) => {
    setDrugs(data);
    const now = new Date().toLocaleString('zh-TW', { hour12: false });
    setLastUpdated(now);
    setFileName(name);

    // Save to local storage
    localStorage.setItem(LOCAL_STORAGE_KEY, JSON.stringify(data));
    localStorage.setItem(LOCAL_STORAGE_META_KEY, JSON.stringify({
      date: now,
      fileName: name
    }));
  };

  const filteredDrugs = useMemo(() => {
    if (!searchTerm) return [];
    
    const lowerTerm = searchTerm.toLowerCase();
    return drugs.filter(drug => 
      drug.drugName.toLowerCase().includes(lowerTerm) || 
      drug.hospitalCode.toLowerCase().includes(lowerTerm)
    );
  }, [drugs, searchTerm]);

  const displayDrugs = searchTerm ? filteredDrugs : drugs.slice(0, 50);
  const totalCount = drugs.length;

  return (
    <div className="min-h-screen bg-gray-50 text-gray-900 font-sans selection:bg-primary-100 selection:text-primary-900">
      
      {/* Header */}
      <header className="sticky top-0 z-30 bg-white/80 backdrop-blur-md border-b border-gray-200 shadow-sm">
        <div className="max-w-7xl mx-auto px-4 sm:px-6 lg:px-8">
          <div className="flex items-center justify-between h-16">
            <div className="flex items-center gap-2">
              <div className="bg-primary-600 p-2 rounded-lg text-white">
                <Database className="w-5 h-5" />
              </div>
              <div>
                <h1 className="text-xl font-bold text-gray-900 tracking-tight">
                  PharmaLocate
                </h1>
                <p className="text-[10px] text-gray-500 font-medium uppercase tracking-wider hidden sm:block">
                  藥品儲位查詢系統
                </p>
              </div>
            </div>

            <button
              onClick={() => setIsUploadOpen(true)}
              className="flex items-center gap-2 px-4 py-2 bg-gray-900 hover:bg-gray-800 text-white text-sm font-medium rounded-lg transition-colors shadow-sm active:scale-95"
            >
              <Upload className="w-4 h-4" />
              <span className="hidden sm:inline">匯入資料</span>
              <span className="sm:hidden">匯入</span>
            </button>
          </div>
        </div>
      </header>

      {/* Main Content */}
      <main className="max-w-7xl mx-auto px-4 sm:px-6 lg:px-8 py-8">
        
        {/* Status Bar */}
        <div className="mb-8 flex flex-col sm:flex-row sm:items-center justify-between gap-4 text-sm bg-white p-4 rounded-xl border border-gray-200 shadow-sm">
          <div className="flex items-center gap-3 text-gray-600">
            <div className="bg-blue-50 p-2 rounded-full">
              <FileText className="w-4 h-4 text-primary-600" />
            </div>
            <div>
              <span className="block text-xs text-gray-400">目前檔案</span>
              <span className="font-medium text-gray-900">{fileName || '尚未匯入檔案'}</span>
            </div>
          </div>
          
          <div className="flex items-center gap-6">
             <div className="flex items-center gap-3 text-gray-600">
              <div className="bg-green-50 p-2 rounded-full">
                <Database className="w-4 h-4 text-green-600" />
              </div>
              <div>
                <span className="block text-xs text-gray-400">總筆數</span>
                <span className="font-medium text-gray-900">{totalCount} 筆藥品</span>
              </div>
            </div>

            {lastUpdated && (
              <div className="flex items-center gap-3 text-gray-600 border-l border-gray-100 pl-6">
                <div className="bg-orange-50 p-2 rounded-full">
                  <RefreshCw className="w-4 h-4 text-orange-600" />
                </div>
                <div>
                  <span className="block text-xs text-gray-400">最後更新</span>
                  <span className="font-medium text-gray-900">{lastUpdated}</span>
                </div>
              </div>
            )}
          </div>
        </div>

        {/* Search Bar */}
        <div className="relative max-w-2xl mx-auto mb-10 group">
          <div className="absolute inset-y-0 left-0 pl-4 flex items-center pointer-events-none">
            <Search className="h-5 w-5 text-gray-400 group-focus-within:text-primary-500 transition-colors" />
          </div>
          <input
            type="text"
            className="block w-full pl-12 pr-4 py-4 bg-white border border-gray-200 rounded-2xl text-gray-900 placeholder-gray-400 focus:outline-none focus:ring-2 focus:ring-primary-500/20 focus:border-primary-500 shadow-sm transition-all text-lg"
            placeholder="輸入院內碼或藥品名稱搜尋..."
            value={searchTerm}
            onChange={(e) => setSearchTerm(e.target.value)}
          />
          <div className="absolute inset-y-0 right-0 pr-4 flex items-center pointer-events-none">
            <span className="text-xs text-gray-300 border border-gray-200 rounded px-2 py-1">
              ESC 清除
            </span>
          </div>
        </div>

        {/* Results */}
        <div className="mb-4 flex items-center justify-between">
          <h2 className="text-lg font-bold text-gray-800 flex items-center gap-2">
            查詢結果
            {searchTerm && <span className="text-sm font-normal text-gray-500">({filteredDrugs.length} 筆)</span>}
          </h2>
        </div>

        <DrugList data={displayDrugs} searchTerm={searchTerm} />
      </main>

      {/* Footer Info */}
      <footer className="border-t border-gray-200 bg-white mt-auto">
        <div className="max-w-7xl mx-auto py-6 px-4 flex flex-col md:flex-row items-center justify-between text-sm text-gray-500">
          <div className="flex items-center gap-2 mb-2 md:mb-0">
            <Info className="w-4 h-4" />
            <span>本系統為離線瀏覽器端應用，資料僅儲存於此裝置。</span>
          </div>
          <div>
            &copy; {new Date().getFullYear()} PharmaLocate. All rights reserved.
          </div>
        </div>
      </footer>

      {/* Modals */}
      <FileUpload 
        isOpen={isUploadOpen} 
        onClose={() => setIsUploadOpen(false)} 
        onDataLoaded={handleDataLoaded} 
      />
    </div>
  );
}

export default App;