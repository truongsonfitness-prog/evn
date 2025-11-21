
import React, { useState, useEffect, useRef, useMemo, useCallback } from "react";
import { createRoot } from "react-dom/client";
import { 
  Search, Upload, Settings, FileText, MapPin, Phone, Copy, 
  Eye, Printer, ChevronDown, ChevronUp, Check, X, RefreshCcw, 
  Moon, Sun, Database, List, Layers, Save, RotateCcw, Share2,
  Mic, Volume2, Zap, Download, Upload as UploadIcon, ArrowLeft,
  Image as ImageIcon, Type, Move, ChevronRight, Filter, SortAsc,
  CheckSquare, Square, Table, Map, RefreshCw, ToggleLeft, ToggleRight,
  Clipboard, PieChart as PieChartIcon, Calendar, Book
} from "lucide-react";
import * as XLSX from "https://cdn.sheetjs.com/xlsx-0.20.0/package/xlsx.mjs";
import html2canvas from "https://esm.sh/html2canvas@1.4.1";
import { openDB } from "https://esm.sh/idb@7.1.1";

// --- Types ---

type Theme = 'light' | 'dark' | 'evn';

interface MappingConfig {
  stt: string;
  bookId: string;
  customerId: string;
  name: string;
  oldName: string;
  debt: string;
  period: string;
  phone: string;
  service: string;
  newIndex: string;
  oldIndex: string;
  consumption: string;
  address: string;
  payDate: string;
  note1: string;
  note2: string;
  loc: string; 
  status: string; // Column F - Tình trạng thu
  paymentStatus: string; // Column T - Cột thanh toán (TC...)
  notificationMethod: string; // Column S - HT Thông báo
}

interface Customer {
  id: string; // unique key (usually customerId)
  stt: string;
  bookId: string;
  customerId: string;
  name: string;
  oldName: string;
  debt: number;
  period: string;
  phone: string;
  service: string;
  newIndex: string;
  oldIndex: string;
  consumption: string;
  address: string;
  payDate: string;
  note1: string;
  note2: string;
  loc: string;
  status: string;
  paymentStatus: string;
  notificationMethod: string;
}

interface FontConfig {
  size: number;
  bold: boolean;
  italic: boolean;
}

interface MarginConfig {
  top: number;
  bottom: number;
  left: number;
  right: number;
}

interface LogoConfig {
  src: string | null;
  width: number; // px
  x: number; // relative
  y: number; // relative
}

interface TemplateConfig {
  logo: LogoConfig;
  headerLines: string[];
  footerLines: string[];
  margins: MarginConfig;
  fonts: {
    header: FontConfig;
    contact: FontConfig;
    label: FontConfig;
    value: FontConfig;
    note: FontConfig;
    footer: FontConfig;
  };
  smsPhone: string;
}

interface AppSettings {
  theme: Theme;
  mapping: MappingConfig;
  itemsPerPage: number;
  roundingIncrement: number;
  printerName: string;
  billConfig: TemplateConfig; // Notification
  receiptConfig: TemplateConfig; // Thermal Receipt
  showPaidCustomers: boolean;
}

// --- Constants & Defaults ---

const DB_NAME = "EVNBillLookupDB";
const DB_STORE = "customers";
const DB_VERSION = 3; // Incremented for schema change (added notificationMethod)

const DEFAULT_MAPPING: MappingConfig = {
  stt: "A", bookId: "B", customerId: "C", name: "D", oldName: "N",
  debt: "E", period: "O", phone: "G", service: "H",
  newIndex: "J", oldIndex: "K", consumption: "L", address: "W",
  payDate: "P", note1: "Q", note2: "R", loc: "X", status: "F",
  paymentStatus: "T", notificationMethod: "S"
};

const DEFAULT_FONT_CONFIG: FontConfig = { size: 12, bold: false, italic: false };

const DEFAULT_RECEIPT_CONFIG: TemplateConfig = {
  logo: { src: null, width: 70, x: 0, y: -5 },
  headerLines: [
    "DIEM PAYPRO TRUONG SON",
    "0964-106-836",
    "Đ/c: ap cay kho, Ho Thi Ky, Thoi Binh, Ca Mau"
  ],
  footerLines: [
    "Hotline: 18009000 ( Miễn phí )",
    "Cảm ơn quý khách đã sử dụng dịch vụ"
  ],
  margins: { top: 10, bottom: 10, left: 0, right: 0 },
  fonts: {
    header: { size: 13, bold: true, italic: false },
    contact: { size: 12, bold: true, italic: false },
    label: { size: 16, bold: false, italic: false },
    value: { size: 16, bold: false, italic: false },
    note: { size: 16, bold: false, italic: false },
    footer: { size: 14, bold: true, italic: false },
  },
  smsPhone: "0919-324-234"
};

const DEFAULT_NOTIFICATION_CONFIG: TemplateConfig = {
  logo: { src: null, width: 100, x: 0, y: 0 },
  headerLines: ["THÔNG BÁO TIỀN ĐIỆN", "Nhân Viên Điện Lực Thới Bình Thông Báo", "----------------"],
  footerLines: ["Vui lòng thanh toán trước 10 tây để tránh nhận giấy ngừng cung cấp điện.", "Xin chân thành cảm ơn"],
  margins: { top: 20, bottom: 20, left: 15, right: 15 }, // Increased margins
  fonts: {
     header: { size: 16, bold: true, italic: false },
     contact: { size: 14, bold: false, italic: false },
     label: { size: 14, bold: true, italic: false },
     value: { size: 14, bold: false, italic: false },
     note: { size: 12, bold: false, italic: true },
     footer: { size: 12, bold: false, italic: true },
  },
  smsPhone: "0919-324-234"
};


const DEFAULT_SETTINGS: AppSettings = {
  theme: 'light',
  mapping: DEFAULT_MAPPING,
  itemsPerPage: 20,
  roundingIncrement: 1, // Default exact
  printerName: "",
  billConfig: DEFAULT_NOTIFICATION_CONFIG,
  receiptConfig: DEFAULT_RECEIPT_CONFIG,
  showPaidCustomers: true,
};

// --- Helpers ---

const formatCurrency = (amount: number, increment: number = 1) => {
  // Standard rounding based on increment.
  // If increment is 1000, 1200 -> 1000, 1500 -> 2000.
  const rounded = increment > 1 ? Math.round(amount / increment) * increment : Math.round(amount);
  return new Intl.NumberFormat('vi-VN').format(rounded) + ' VND';
};

const formatNotificationCurrency = (amount: number) => {
    // Round UP to nearest 1000 for Notification (Specific Rule)
    const rounded = Math.ceil(amount / 1000) * 1000;
    return new Intl.NumberFormat('vi-VN').format(rounded) + ' VND';
};

const formatPeriod = (period: string) => {
    if (!period) return "";
    
    // Check for Excel Serial (only digits, length usually > 3 to avoid confusing short numbers)
    if (/^\d+$/.test(period) && period.length > 3) {
         const serial = parseInt(period);
         const utc_days  = Math.floor(serial - 25569);
         const utc_value = utc_days * 86400;                                        
         const date_info = new Date(utc_value * 1000);
         const m = String(date_info.getMonth() + 1).padStart(2, '0');
         const y = date_info.getFullYear();
         return `Tháng ${m}/${y}`;
    }

    if (period.toLowerCase().startsWith('tháng')) return period;
    return `Tháng ${period}`;
};

const parseExcelDate = (serial: number | string) => {
  if (!serial) return "";
  if (typeof serial === 'string') return serial;
  // Excel date serial to JS Date
  const utc_days  = Math.floor(serial - 25569);
  const utc_value = utc_days * 86400;                                        
  const date_info = new Date(utc_value * 1000);
  return date_info.toLocaleDateString('vi-VN');
};

const removeVietnameseTones = (str: string) => {
    str = str.replace(/à|á|ạ|ả|ã|â|ầ|ấ|ậ|ẩ|ẫ|ă|ằ|ắ|ặ|ẳ|ẵ/g,"a"); 
    str = str.replace(/è|é|ẹ|ẻ|ẽ|ê|ề|ế|ệ|ể|ễ/g,"e"); 
    str = str.replace(/ì|í|ị|ỉ|ĩ/g,"i"); 
    str = str.replace(/ò|ó|ọ|ỏ|õ|ô|ồ|ố|ộ|ổ|ỗ|ơ|ờ|ớ|ợ|ở|ỡ/g,"o"); 
    str = str.replace(/ù|ú|ụ|ủ|ũ|ư|ừ|ứ|ự|ử|ữ/g,"u"); 
    str = str.replace(/ỳ|ý|ỵ|ỷ|ỹ/g,"y"); 
    str = str.replace(/đ/g,"d");
    str = str.replace(/À|Á|Ạ|Ả|Ã|Â|Ầ|Ấ|Ậ|Ẩ|Ẫ|Ă|Ằ|Ắ|Ặ|Ẳ|Ẵ/g, "A");
    str = str.replace(/È|É|Ẹ|Ẻ|Ẽ|Ê|Ề|Ế|Ệ|Ể|Ễ/g, "E");
    str = str.replace(/Ì|Í|Ị|Ỉ|Ĩ/g, "I");
    str = str.replace(/Ò|Ó|Ọ|Ỏ|Õ|Ô|Ồ|Ố|Ộ|Ổ|Ỗ|Ơ|Ờ|Ớ|Ợ|Ở|Ỡ/g, "O");
    str = str.replace(/Ù|Ú|Ụ|Ủ|Ũ|Ư|Ừ|Ứ|Ự|Ử|Ữ/g, "U");
    str = str.replace(/Ỳ|Ý|Ỵ|Ỷ|Ỹ/g, "Y");
    str = str.replace(/Đ/g, "D");
    return str;
}

// --- Database ---

const initDB = async () => {
  return openDB(DB_NAME, DB_VERSION, {
    upgrade(db, oldVersion, newVersion) {
      if (!db.objectStoreNames.contains(DB_STORE)) {
        db.createObjectStore(DB_STORE, { keyPath: 'id' });
      } else {
         // If existing, clear it to ensure schema updates (simplification for this app)
         // Ideally we'd handle migration better, but for a cache DB this is fine
         db.deleteObjectStore(DB_STORE);
         db.createObjectStore(DB_STORE, { keyPath: 'id' });
      }
    },
  });
};

const saveCustomersToDB = async (customers: Customer[]) => {
  const db = await initDB();
  const tx = db.transaction(DB_STORE, 'readwrite');
  await tx.store.clear();
  for (const c of customers) {
    await tx.store.add(c);
  }
  await tx.done;
};

const getCustomersFromDB = async (): Promise<Customer[]> => {
  const db = await initDB();
  return db.getAll(DB_STORE);
};

// --- Components ---

const Modal = ({ isOpen, onClose, title, children }: { isOpen: boolean; onClose: () => void; title: string; children?: React.ReactNode }) => {
  if (!isOpen) return null;
  return (
    <div className="fixed inset-0 z-50 flex items-center justify-center bg-black bg-opacity-50 p-4">
      <div className="neu-flat p-6 rounded-2xl w-full max-w-md max-h-[90vh] overflow-y-auto relative bg-white dark:bg-gray-800">
        <button onClick={onClose} className="absolute top-4 right-4 p-2 rounded-full hover:bg-gray-200 dark:hover:bg-gray-700">
          <X size={20} />
        </button>
        <h2 className="text-xl font-bold mb-4 dark:text-white">{title}</h2>
        {children}
      </div>
    </div>
  );
};

const ImportConfigModal = ({ 
  isOpen, 
  onClose, 
  sheetNames, 
  onSync 
}: { 
  isOpen: boolean, 
  onClose: () => void, 
  sheetNames: string[], 
  onSync: (sheetName: string, headerRow: number, mapping: MappingConfig) => void 
}) => {
    const [selectedSheet, setSelectedSheet] = useState(sheetNames[0] || "");
    const [headerRow, setHeaderRow] = useState(2);
    const [mapping, setMapping] = useState(DEFAULT_SETTINGS.mapping);

    useEffect(() => {
        const preferred = sheetNames.find(s => s.toLowerCase().includes('thu'));
        if (preferred) setSelectedSheet(preferred);
        else if (sheetNames.length > 0) setSelectedSheet(sheetNames[0]);
    }, [sheetNames]);

    return (
        <Modal isOpen={isOpen} onClose={onClose} title="Cấu hình Nhập dữ liệu">
            <div className="space-y-4">
                <div>
                    <label className="block text-sm font-bold mb-1">Chọn Sheet dữ liệu</label>
                    <select 
                        value={selectedSheet} 
                        onChange={e => setSelectedSheet(e.target.value)}
                        className="w-full p-2 border rounded"
                    >
                        {sheetNames.map(s => <option key={s} value={s}>{s}</option>)}
                    </select>
                </div>
                
                <div>
                    <label className="block text-sm font-bold mb-1">Dòng bắt đầu dữ liệu</label>
                    <input 
                        type="number" 
                        value={headerRow} 
                        onChange={e => setHeaderRow(Number(e.target.value))}
                        className="w-full p-2 border rounded"
                    />
                    <p className="text-xs text-gray-500 mt-1">Nhập số dòng chứa dữ liệu đầu tiên (Ví dụ: Dòng 2). Tiêu đề sẽ bị bỏ qua.</p>
                </div>

                <div className="border-t pt-4">
                     <h3 className="font-bold mb-2">Ánh xạ cột (Cột Excel)</h3>
                     <div className="grid grid-cols-2 gap-2 max-h-60 overflow-y-auto p-1">
                         {Object.keys(mapping).map((key) => (
                             <div key={key}>
                                 <label className="block text-xs capitalize text-gray-600">{key}</label>
                                 <input 
                                    type="text" 
                                    value={(mapping as any)[key]}
                                    onChange={e => setMapping({...mapping, [key]: e.target.value})}
                                    className="w-full p-1 border rounded text-sm uppercase"
                                 />
                             </div>
                         ))}
                     </div>
                </div>

                <button 
                    onClick={() => onSync(selectedSheet, headerRow, mapping)}
                    className="w-full bg-blue-600 text-white py-3 rounded-xl font-bold shadow-lg mt-4 flex items-center justify-center gap-2"
                >
                    <RefreshCcw size={18}/> Đồng bộ & Vào Tra cứu
                </button>
            </div>
        </Modal>
    )
}

const FontSettings = ({ 
  config, 
  onChange, 
  label 
}: { 
  config: FontConfig, 
  onChange: (c: FontConfig) => void, 
  label: string 
}) => (
  <div className="mb-2 flex items-center justify-between p-2 bg-gray-50 dark:bg-gray-700 rounded">
    <span className="text-sm font-medium dark:text-gray-200 w-1/3">{label}</span>
    <div className="flex items-center space-x-2">
      <input 
        type="number" 
        value={config.size} 
        onChange={(e) => onChange({...config, size: Number(e.target.value)})}
        className="w-12 p-1 border rounded text-center text-sm"
      />
      <button 
        onClick={() => onChange({...config, bold: !config.bold})}
        className={`p-1 rounded ${config.bold ? 'bg-blue-500 text-white' : 'bg-gray-200 dark:bg-gray-600'}`}
      >
        B
      </button>
      <button 
        onClick={() => onChange({...config, italic: !config.italic})}
        className={`p-1 rounded ${config.italic ? 'bg-blue-500 text-white' : 'bg-gray-200 dark:bg-gray-600'}`}
      >
        I
      </button>
    </div>
  </div>
);

const SettingsSection = ({ 
  config, 
  onChange, 
  title 
}: { 
  config: TemplateConfig, 
  onChange: (newConfig: TemplateConfig) => void, 
  title: string 
}) => {
  const [collapsed, setCollapsed] = useState(true);

  const handleFontChange = (key: keyof TemplateConfig['fonts'], newVal: FontConfig) => {
    onChange({
      ...config,
      fonts: { ...config.fonts, [key]: newVal }
    });
  };

  const handleMarginChange = (key: keyof MarginConfig, val: number) => {
    onChange({
      ...config,
      margins: { ...config.margins, [key]: val }
    });
  };

  const handleLogoUpload = (e: React.ChangeEvent<HTMLInputElement>) => {
    const file = e.target.files?.[0];
    if (file) {
      const reader = new FileReader();
      reader.onloadend = () => {
        onChange({ ...config, logo: { ...config.logo, src: reader.result as string } });
      };
      reader.readAsDataURL(file);
    }
  };

  return (
    <div className="mb-4 neu-pressed p-4 rounded-xl">
      <div 
        className="flex justify-between items-center cursor-pointer"
        onClick={() => setCollapsed(!collapsed)}
      >
        <h3 className="font-bold text-lg text-blue-600 dark:text-blue-400">{title}</h3>
        {collapsed ? <ChevronDown size={20} /> : <ChevronUp size={20} />}
      </div>

      {!collapsed && (
        <div className="mt-4 space-y-4">
          {/* Logo Config */}
          <div className="space-y-2">
            <h4 className="font-semibold text-sm dark:text-gray-300">Logo</h4>
            <div className="flex flex-col space-y-2">
              {config.logo.src && (
                 <img src={config.logo.src} alt="Logo" style={{ height: 50, objectFit: 'contain' }} />
              )}
              <div className="grid grid-cols-2 gap-2">
                <label className="text-xs">Kích thước (px)</label>
                <input 
                  type="number" 
                  value={config.logo.width}
                  onChange={e => onChange({...config, logo: {...config.logo, width: Number(e.target.value)}})}
                  className="p-1 border rounded text-sm"
                />
                 <label className="text-xs">Ngang (X)</label>
                <input 
                  type="number" 
                  value={config.logo.x}
                  onChange={e => onChange({...config, logo: {...config.logo, x: Number(e.target.value)}})}
                  className="p-1 border rounded text-sm"
                />
                 <label className="text-xs">Dọc (Y)</label>
                <input 
                  type="number" 
                  value={config.logo.y}
                  onChange={e => onChange({...config, logo: {...config.logo, y: Number(e.target.value)}})}
                  className="p-1 border rounded text-sm"
                />
              </div>
               <div className="flex gap-2">
                  <label className="flex-1 cursor-pointer bg-blue-500 text-white py-2 rounded text-center text-xs">
                    <UploadIcon size={14} className="inline mr-1"/> Tải logo
                    <input type="file" accept="image/*" className="hidden" onChange={handleLogoUpload} />
                  </label>
                  <button 
                    onClick={() => onChange({...config, logo: { ...config.logo, src: null }})}
                    className="bg-red-500 text-white py-2 px-3 rounded text-xs"
                  >
                    Xóa
                  </button>
               </div>
            </div>
          </div>

           {/* Header Lines */}
           <div className="space-y-2">
            <h4 className="font-semibold text-sm dark:text-gray-300">Tiêu đề (Header)</h4>
            {config.headerLines.map((line, idx) => (
              <input
                key={idx}
                value={line}
                onChange={(e) => {
                  const newLines = [...config.headerLines];
                  newLines[idx] = e.target.value;
                  onChange({...config, headerLines: newLines});
                }}
                className="w-full p-2 border rounded text-sm"
                placeholder={`Dòng ${idx + 1}`}
              />
            ))}
          </div>
          
          {/* SMS Phone */}
           <div className="space-y-2">
            <h4 className="font-semibold text-sm dark:text-gray-300">SĐT nhận SMS</h4>
            <input
                value={config.smsPhone}
                onChange={(e) => onChange({...config, smsPhone: e.target.value})}
                className="w-full p-2 border rounded text-sm"
                placeholder="Nhập SĐT"
              />
          </div>

          {/* Margins */}
           <div className="space-y-2">
            <h4 className="font-semibold text-sm dark:text-gray-300">Khoảng trống (Margins px)</h4>
            <div className="grid grid-cols-2 gap-2">
               <div>
                 <label className="text-xs">Trên</label>
                 <input type="number" value={config.margins.top} onChange={e => handleMarginChange('top', Number(e.target.value))} className="w-full p-1 border rounded"/>
               </div>
               <div>
                 <label className="text-xs">Dưới</label>
                 <input type="number" value={config.margins.bottom} onChange={e => handleMarginChange('bottom', Number(e.target.value))} className="w-full p-1 border rounded"/>
               </div>
               <div>
                 <label className="text-xs">Trái</label>
                 <input type="number" value={config.margins.left} onChange={e => handleMarginChange('left', Number(e.target.value))} className="w-full p-1 border rounded"/>
               </div>
               <div>
                 <label className="text-xs">Phải</label>
                 <input type="number" value={config.margins.right} onChange={e => handleMarginChange('right', Number(e.target.value))} className="w-full p-1 border rounded"/>
               </div>
            </div>
          </div>

          {/* Fonts */}
          <div className="space-y-2">
             <h4 className="font-semibold text-sm dark:text-gray-300">Kiểu chữ</h4>
             <FontSettings config={config.fonts.header} onChange={c => handleFontChange('header', c)} label="Tiêu đề" />
             <FontSettings config={config.fonts.contact} onChange={c => handleFontChange('contact', c)} label="Thông tin liên hệ" />
             <FontSettings config={config.fonts.label} onChange={c => handleFontChange('label', c)} label="Nhãn mục" />
             <FontSettings config={config.fonts.value} onChange={c => handleFontChange('value', c)} label="Giá trị mục" />
             <FontSettings config={config.fonts.note} onChange={c => handleFontChange('note', c)} label="Lưu ý" />
             <FontSettings config={config.fonts.footer} onChange={c => handleFontChange('footer', c)} label="Chân trang" />
          </div>

           {/* Footer Lines */}
           <div className="space-y-2">
            <h4 className="font-semibold text-sm dark:text-gray-300">Chân trang (Footer)</h4>
            {config.footerLines.map((line, idx) => (
              <input
                key={idx}
                value={line}
                onChange={(e) => {
                  const newLines = [...config.footerLines];
                  newLines[idx] = e.target.value;
                  onChange({...config, footerLines: newLines});
                }}
                className="w-full p-2 border rounded text-sm"
                placeholder={`Dòng ${idx + 1}`}
              />
            ))}
          </div>
        </div>
      )}
    </div>
  );
};

// --- Bill/Receipt Templates ---

const ReceiptTemplate = ({ 
    customer, 
    config, 
    isSummary = false, 
    summaryTotal = 0, 
    summaryList = [], 
    roundingIncrement = 1 
}: { 
    customer: Customer | null, 
    config: TemplateConfig, 
    isSummary?: boolean, 
    summaryTotal?: number, 
    summaryList?: Customer[], 
    roundingIncrement?: number
}) => {
  const containerRef = useRef<HTMLDivElement>(null);

  // Generate Transaction ID: 15 digits (YYMMDDHHMMSS + 3 random)
  const transId = useMemo(() => {
      const now = new Date();
      const yy = now.getFullYear().toString().slice(-2);
      const MM = String(now.getMonth() + 1).padStart(2, '0');
      const dd = String(now.getDate()).padStart(2, '0');
      const HH = String(now.getHours()).padStart(2, '0');
      const mm = String(now.getMinutes()).padStart(2, '0');
      const ss = String(now.getSeconds()).padStart(2, '0');
      const rnd = Math.floor(Math.random() * 1000).toString().padStart(3, '0');
      return `${yy}${MM}${dd}${HH}${mm}${ss}${rnd}`;
  }, []);

  const styleText = (font: FontConfig) => ({
    fontSize: `${font.size}px`,
    fontWeight: font.bold ? 'bold' : 'normal',
    fontStyle: font.italic ? 'italic' : 'normal',
  });
  
  const RECEIPT_WIDTH = "226px";

  return (
    <div className="flex flex-col items-center mt-4">
      <div 
        id="receipt-print-area" 
        ref={containerRef}
        className="bg-white text-black overflow-hidden relative font-receipt leading-tight"
        style={{
            width: RECEIPT_WIDTH,
            paddingTop: `${config.margins.top}px`,
            paddingBottom: `${config.margins.bottom}px`,
            paddingLeft: `${config.margins.left}px`,
            paddingRight: `${config.margins.right}px`,
        }}
      >
        {/* Header */}
        <div className="flex flex-row items-start mb-2 relative">
            {config.logo.src && (
                <img 
                  src={config.logo.src} 
                  alt="logo" 
                  className="absolute z-10"
                  style={{ 
                      width: `${config.logo.width}px`,
                      top: `${config.logo.y}px`,
                      left: `${config.logo.x}px`,
                  }} 
                />
            )}
            <div className="w-full pl-[80px] text-left">
               {config.headerLines.map((line, idx) => (
                 <div key={idx} style={{...styleText(config.fonts.header), overflowWrap: 'break-word', wordBreak: 'break-word'}}>
                    {line}
                 </div>
               ))}
            </div>
        </div>

        <div className="border-b border-dashed border-black my-1"></div>

        {isSummary ? (
            // SUMMARY MODE
            <div>
                 <div className="text-center mb-2" style={styleText(config.fonts.header)}>
                    TỔNG HỢP TIỀN ĐIỆN
                 </div>
                 <div className="text-center mb-2" style={styleText(config.fonts.value)}>
                    {new Date().toLocaleString('vi-VN')}
                 </div>
                 
                 {/* Detailed List of Customers */}
                 <div className="border-b border-dashed border-black my-1"></div>
                 {summaryList.map((c, idx) => (
                    <div key={idx} className="mb-2 pb-1 border-b border-dashed border-gray-300 last:border-0">
                        <div style={{...styleText(config.fonts.label), fontWeight: 'bold'}}>{c.name}</div>
                        <div className="flex justify-between items-center text-xs">
                            <span>{c.customerId}</span>
                            <span>{c.bookId}</span>
                        </div>
                        <div className="flex justify-between items-center mt-1">
                             <span className="text-xs">{formatPeriod(c.period)}</span>
                             <span style={{...styleText(config.fonts.value), fontWeight: 'bold'}}>{formatCurrency(c.debt, roundingIncrement)}</span>
                        </div>
                    </div>
                 ))}
                 <div className="border-b border-dashed border-black my-1"></div>

                  <div className="flex flex-wrap justify-between items-baseline mb-1">
                      <span className="whitespace-nowrap flex-shrink-0" style={styleText(config.fonts.label)}>SL Khách hàng:</span>
                      <span className="text-right break-words w-full" style={styleText(config.fonts.value)}>
                          {summaryList.length}
                      </span>
                  </div>
                   <div className="flex flex-wrap justify-between items-baseline mb-1">
                      <span className="whitespace-nowrap flex-shrink-0" style={styleText(config.fonts.label)}>Tổng tiền:</span>
                      <span className="text-right break-words w-full" style={styleText(config.fonts.value)}>
                          {formatCurrency(summaryTotal, roundingIncrement)}
                      </span>
                  </div>
            </div>
        ) : (
            // INDIVIDUAL BILL MODE
            customer && (
                <>
                {/* Fields */}
                {[
                    { label: "Tên dịch vụ:", value: "Tiền điện" },
                    { label: "Mã giao dịch:", value: transId }, 
                    { label: "Số tiền giao dịch:", value: formatCurrency(customer.debt, roundingIncrement) },
                    { label: "Tên khách hàng:", value: customer.name },
                    { label: "Mã khách hàng:", value: customer.customerId }, 
                    { label: "Phí tiện ích NCCDV quy định:", value: "0 VND" },
                    { label: "Tổng tiền thanh toán thành công:", value: formatCurrency(customer.debt, roundingIncrement) },
                    { label: "Mã thanh toán:", value: customer.customerId }, 
                    { label: "Thời gian giao dịch:", value: "" }, // Special layout for time
                    { label: "Kỳ thanh toán:", value: "" }, // Special layout for period
                    { label: "Tiền điện:", value: "" }, // Special layout
                    { label: "Họ tên người đóng tiền:", value: `DV Pham Truong Son` }, 
                    { label: "SĐT nhận SMS:", value: config.smsPhone },
                    { label: "Lưu ý:", value: "" },
                ].map((item, idx) => {
                    // Custom Render Logic based on the specific image layout
                    
                    if (item.label === "Thời gian giao dịch:") {
                        return (
                            <div key={idx} className="mb-1">
                                <div style={styleText(config.fonts.label)}>{item.label}</div>
                                <div className="text-right" style={styleText(config.fonts.value)}>
                                   {new Date().toLocaleTimeString('vi-VN', {hour: '2-digit', minute:'2-digit'})} {new Date().toLocaleDateString('vi-VN')}
                                </div>
                            </div>
                        )
                    }
                    if (item.label === "Kỳ thanh toán:") {
                        return (
                            <div key={idx} className="mb-1">
                                <div style={styleText(config.fonts.label)}>{item.label}</div>
                                <div className="flex justify-between items-baseline">
                                   <span style={{...styleText(config.fonts.value), fontWeight: 'bold'}}>{formatPeriod(customer.period)}</span>
                                   <span style={{...styleText(config.fonts.value), fontWeight: 'bold'}}>{formatCurrency(customer.debt, roundingIncrement)}</span>
                                </div>
                            </div>
                        )
                    }
                    if (item.label === "Tiền điện:") {
                        return (
                             <div key={idx} className="mb-1">
                                <div style={styleText(config.fonts.label)}>{item.label}</div>
                                <div className="text-right" style={styleText(config.fonts.value)}>
                                   {formatCurrency(customer.debt, roundingIncrement)} - Thành công
                                </div>
                            </div>
                        )
                    }
                    if (item.label === "Lưu ý:") {
                         return (
                             <div key={idx} className="mb-1">
                                <div style={styleText(config.fonts.label)}>{item.label}</div>
                                <div style={{...styleText(config.fonts.note), wordBreak: 'break-word'}}>
                                   Đối với giao dịch "Đang xử lý"<br/>
                                   Khách hàng cần kiểm tra lại thông<br/>
                                   tin cuối với Kênh bán
                                </div>
                                <div style={{ height: `${config.fonts.value.size * 0.7}px` }}></div>
                            </div>
                        )
                    }

                    // Standard Row with intelligent wrapping
                    // min-width on value forces wrapping if remaining space is too small (<80px approx)
                    // flex-wrap allows the value to drop to the next line
                    // text-right ensures it aligns right when wrapped or not
                    return (
                    <div key={idx} className="flex flex-wrap justify-between items-baseline mb-1">
                        <span className="whitespace-nowrap flex-shrink-0 mr-2" style={styleText(config.fonts.label)}>
                            {item.label}
                        </span>
                        <span className="text-right break-words flex-1 min-w-[80px]" style={{
                            ...styleText(config.fonts.value), 
                        }}>
                            {item.value}
                        </span>
                    </div>
                    );
                })}
                </>
            )
        )}

        <div className="border-b border-dashed border-black my-1"></div>

        {/* Footer */}
        <div className="text-center mt-2">
            {config.footerLines.map((line, idx) => (
                <div key={idx} style={{...styleText(config.fonts.footer), overflowWrap: 'break-word', wordBreak: 'break-word'}}>
                    {line}
                </div>
            ))}
        </div>
      </div>
    </div>
  );
};

// Notification Template (Simpler, different logo)
const NotificationTemplate = ({ customer, config }: { customer: Customer, config: TemplateConfig }) => {
    const styleText = (font: FontConfig) => ({
        fontSize: `${font.size}px`,
        fontWeight: font.bold ? 'bold' : 'normal',
        fontStyle: font.italic ? 'italic' : 'normal',
      });
      
      const RECEIPT_WIDTH = "226px";

      return (
        <div className="flex flex-col items-center mt-4">
          <div 
            id="notification-print-area" 
            className="bg-white text-black overflow-hidden relative font-receipt leading-tight"
            style={{
                width: RECEIPT_WIDTH,
                paddingTop: `${config.margins.top}px`,
                paddingBottom: `${config.margins.bottom}px`,
                paddingLeft: `${config.margins.left}px`,
                paddingRight: `${config.margins.right}px`,
                minHeight: '350px', // Provide minimum height for longer look
            }}
          >
            {/* Header */}
            <div className="flex flex-col items-center mb-4">
                {config.logo.src && (
                    <img 
                      src={config.logo.src} 
                      alt="logo" 
                      style={{ 
                          width: `${config.logo.width}px`,
                          marginBottom: '10px'
                      }} 
                    />
                )}
                 {config.headerLines.map((line, idx) => (
                     <div key={idx} style={styleText(config.fonts.header)} className="mb-1 text-center">
                        {line}
                     </div>
                   ))}
            </div>
    
            <div className="border-b border-dashed border-black my-3"></div>
    
            {/* Basic Info - Added CSM, CSC, Consumption */}
            {[
                { label: "Khách hàng:", value: customer.name },
                { label: "Mã KH:", value: customer.customerId },
                { label: "Mã quyển:", value: customer.bookId },
                { label: "CSM:", value: customer.newIndex },
                { label: "CSC:", value: customer.oldIndex },
                { label: "Tiêu thụ:", value: `${customer.consumption} kWh` },
                { label: "Kỳ:", value: formatPeriod(customer.period) },
                { label: "Số tiền:", value: formatNotificationCurrency(customer.debt) },
            ].map((item, idx) => (
                <div key={idx} className="flex flex-wrap justify-between items-baseline mb-3">
                    <span className="whitespace-nowrap flex-shrink-0 mr-2" style={styleText(config.fonts.label)}>
                    {item.label}
                    </span>
                    <span className="text-right break-words flex-1 min-w-[80px]" style={styleText(config.fonts.value)}>
                    {item.value}
                    </span>
                </div>
            ))}
    
            <div className="border-b border-dashed border-black my-3"></div>
    
            {/* Footer */}
            <div className="text-center mt-4 pb-4">
                {config.footerLines.map((line, idx) => (
                    <div key={idx} style={styleText(config.fonts.footer)} className="mb-1">
                        {line}
                    </div>
                ))}
            </div>
          </div>
        </div>
      );
}

// --- Statistics Components ---
const PieChart = ({ data }: { data: { name: string, value: number, color: string }[] }) => {
    const total = data.reduce((acc, cur) => acc + cur.value, 0);
    let accumulatedAngle = 0;
    
    if (total === 0) return <div className="text-center text-gray-500">Không có dữ liệu</div>;

    return (
        <div className="flex flex-col items-center">
            <svg width="200" height="200" viewBox="0 0 42 42" className="transform -rotate-90">
                {data.map((slice, i) => {
                    if (slice.value === 0) return null;
                    const percentage = (slice.value / total) * 100;
                    const strokeDasharray = `${percentage} ${100 - percentage}`;
                    const offset = accumulatedAngle;
                    accumulatedAngle += percentage; // stroke-dashoffset is effectively cumulative in this hacky svg approach for some, but actually better to use stroke-dasharray + stroke-dashoffset properly.
                    // Easier approach for React SVGs without path calc: use circle with heavy stroke
                    
                    // Recalculate dashoffset: It starts at 0 (3 o'clock rotated to 12). 
                    // The gap is the second number. The first number is the length.
                    // We need to rotate the circle for the next segment.
                    // However, stacking circles is easier if we rotate the svg element itself or use stroke-dashoffset.
                    // Let's use the cumulative percent for rotation prop.
                    const rot = (offset / 100) * 360;

                    return (
                        <circle
                            key={i}
                            cx="21"
                            cy="21"
                            r="15.91549430918954"
                            fill="transparent"
                            stroke={slice.color}
                            strokeWidth="5"
                            strokeDasharray={`${percentage} ${100 - percentage}`}
                            strokeDashoffset="0" // always 0, we rotate the circle element
                            style={{ transformOrigin: 'center', transform: `rotate(${rot}deg)` }}
                        />
                    );
                })}
            </svg>
            <div className="mt-4 grid grid-cols-2 gap-2">
                {data.map((slice, i) => (
                    <div key={i} className="flex items-center text-xs">
                        <span className="w-3 h-3 rounded-full mr-2" style={{backgroundColor: slice.color}}></span>
                        <span className="dark:text-gray-300">{slice.name}: {slice.value} ({((slice.value/total)*100).toFixed(1)}%)</span>
                    </div>
                ))}
                <div className="col-span-2 text-center font-bold pt-2 dark:text-white">
                    Tổng: {total}
                </div>
            </div>
        </div>
    )
}

const StatisticsSection = ({ customers, roundingIncrement }: { customers: Customer[], roundingIncrement: number }) => {
    const [subTab, setSubTab] = useState<'chart' | 'date' | 'book'>('chart');

    // --- Data Processing for Chart (Status - Column F) ---
    const statusData = useMemo(() => {
        const counts: Record<string, number> = {};
        customers.forEach(c => {
            let st = (c.status || "Chưa thu").trim();
            if (!st) st = "Chưa thu";
            // Standardize basic statuses for better grouping, or keep raw
            // Let's try to group loosely if requested, but user asked for Column F explicitly.
            // We will just capitalize first letter to dedupe slightly
            st = st.charAt(0).toUpperCase() + st.slice(1).toLowerCase();
            counts[st] = (counts[st] || 0) + 1;
        });

        // Map to colors
        const palette = ['#ef4444', '#22c55e', '#eab308', '#3b82f6', '#a855f7', '#f97316', '#64748b'];
        return Object.keys(counts).map((key, idx) => {
             let color = palette[idx % palette.length];
             if(key.toLowerCase().includes('đã thu')) color = '#22c55e'; // Green
             if(key.toLowerCase().includes('chưa thu')) color = '#ef4444'; // Red
             if(key.toLowerCase().includes('mượn')) color = '#a855f7'; // Purple
             if(key.toLowerCase().includes('24h')) color = '#f97316'; // Orange
             return { name: key, value: counts[key], color };
        }).sort((a,b) => b.value - a.value);
    }, [customers]);

    // --- Data Processing for Date ---
    const dateData = useMemo(() => {
        const stats: Record<string, {count: number, total: number}> = {};
        customers.forEach(c => {
            const date = c.payDate || "Chưa có ngày";
            if(!stats[date]) stats[date] = { count: 0, total: 0 };
            stats[date].count++;
            stats[date].total += c.debt;
        });
        return Object.keys(stats).map(date => ({
            date,
            ...stats[date]
        })).sort((a,b) => {
             // simple string sort for dates mostly works for dd/mm/yyyy if consistent, otherwise standard sort
             if(a.date === 'Chưa có ngày') return 1;
             if(b.date === 'Chưa có ngày') return -1;
             return a.date.localeCompare(b.date);
        });
    }, [customers]);

    // --- Data Processing for Book ID ---
    const bookData = useMemo(() => {
         const stats: Record<string, {count: number, total: number}> = {};
         customers.forEach(c => {
            const book = c.bookId || "Không xác định";
            if(!stats[book]) stats[book] = { count: 0, total: 0 };
            stats[book].count++;
            stats[book].total += c.debt;
         });
         return Object.keys(stats).map(book => ({
            book,
            ...stats[book]
        })).sort((a,b) => a.book.localeCompare(b.book));
    }, [customers]);

    return (
        <div className="h-full flex flex-col">
            <div className="flex p-2 gap-2 bg-white dark:bg-gray-800 shadow-sm">
                <button 
                    onClick={() => setSubTab('chart')}
                    className={`flex-1 py-2 rounded-lg flex justify-center items-center gap-2 ${subTab === 'chart' ? 'bg-blue-100 text-blue-600 font-bold' : 'text-gray-600'}`}
                >
                    <PieChartIcon size={18} /> Biểu đồ
                </button>
                <button 
                     onClick={() => setSubTab('date')}
                     className={`flex-1 py-2 rounded-lg flex justify-center items-center gap-2 ${subTab === 'date' ? 'bg-blue-100 text-blue-600 font-bold' : 'text-gray-600'}`}
                >
                    <Calendar size={18} /> Theo Ngày
                </button>
                <button 
                     onClick={() => setSubTab('book')}
                     className={`flex-1 py-2 rounded-lg flex justify-center items-center gap-2 ${subTab === 'book' ? 'bg-blue-100 text-blue-600 font-bold' : 'text-gray-600'}`}
                >
                    <Book size={18} /> Theo Quyển
                </button>
            </div>

            <div className="flex-1 overflow-y-auto p-4">
                {subTab === 'chart' && (
                    <div className="neu-flat p-6 bg-white dark:bg-gray-800 rounded-xl flex flex-col items-center justify-center">
                        <h3 className="text-lg font-bold mb-4 dark:text-white">Tình trạng thu (Cột F)</h3>
                        <PieChart data={statusData} />
                    </div>
                )}

                {subTab === 'date' && (
                    <div className="neu-flat bg-white dark:bg-gray-800 rounded-xl overflow-hidden">
                        <table className="w-full text-sm text-left">
                            <thead className="bg-gray-100 dark:bg-gray-700 dark:text-gray-200">
                                <tr>
                                    <th className="p-3">Ngày</th>
                                    <th className="p-3 text-center">SL</th>
                                    <th className="p-3 text-right">Tổng tiền</th>
                                </tr>
                            </thead>
                            <tbody className="divide-y dark:divide-gray-600 dark:text-gray-300">
                                {dateData.map((item, idx) => (
                                    <tr key={idx}>
                                        <td className="p-3">{item.date}</td>
                                        <td className="p-3 text-center">{item.count}</td>
                                        <td className="p-3 text-right font-bold text-blue-600">{formatCurrency(item.total, roundingIncrement)}</td>
                                    </tr>
                                ))}
                            </tbody>
                        </table>
                    </div>
                )}

                 {subTab === 'book' && (
                    <div className="neu-flat bg-white dark:bg-gray-800 rounded-xl overflow-hidden">
                         <table className="w-full text-sm text-left">
                            <thead className="bg-gray-100 dark:bg-gray-700 dark:text-gray-200">
                                <tr>
                                    <th className="p-3">Mã Quyển</th>
                                    <th className="p-3 text-center">SL</th>
                                    <th className="p-3 text-right">Tổng tiền</th>
                                </tr>
                            </thead>
                            <tbody className="divide-y dark:divide-gray-600 dark:text-gray-300">
                                {bookData.map((item, idx) => (
                                    <tr key={idx}>
                                        <td className="p-3 font-medium">{item.book}</td>
                                        <td className="p-3 text-center">{item.count}</td>
                                        <td className="p-3 text-right font-bold text-blue-600">{formatCurrency(item.total, roundingIncrement)}</td>
                                    </tr>
                                ))}
                            </tbody>
                        </table>
                    </div>
                )}
            </div>
        </div>
    )
}


// --- Main Application ---

const App = () => {
  // State
  const [customers, setCustomers] = useState<Customer[]>([]);
  const [displayCustomers, setDisplayCustomers] = useState<Customer[]>([]);
  const [searchTerm, setSearchTerm] = useState("");
  const [settings, setSettings] = useState<AppSettings>(() => {
    const saved = localStorage.getItem('evn_settings');
    return saved ? JSON.parse(saved) : DEFAULT_SETTINGS;
  });
  const [activeTab, setActiveTab] = useState<'search' | 'stats' | 'settings'>('search');
  const [isImporting, setIsImporting] = useState(false);
  
  // Import Config State
  const [workbook, setWorkbook] = useState<any>(null);
  const [showImportModal, setShowImportModal] = useState(false);
  const [sheetNames, setSheetNames] = useState<string[]>([]);

  // Pagination & State Preservation
  const [currentPage, setCurrentPage] = useState(1);
  const [inputPage, setInputPage] = useState("1");
  const [savedPosition, setSavedPosition] = useState<{page: number, scroll: number} | null>(null);
  
  // Selection & Bulk Actions
  const [selectedIds, setSelectedIds] = useState<Set<string>>(new Set());
  const [isSelectionMode, setIsSelectionMode] = useState(false);
  const [showSummaryModal, setShowSummaryModal] = useState(false);

  // Copy Menu State
  const [copyMenuId, setCopyMenuId] = useState<string | null>(null);

  // Filters & Sort
  const [filters, setFilters] = useState({
      date: '',
      bookId: '',
      status: 'all', // all, paid, unpaid, 24h
      notification: '' // Column S filter
  });
  const [sortConfig, setSortConfig] = useState({ key: 'stt', direction: 'asc' as 'asc' | 'desc' });
  const [showFilterPanel, setShowFilterPanel] = useState(false);

  // Printing/Modals
  const [previewCustomer, setPreviewCustomer] = useState<Customer | null>(null);
  const [previewMode, setPreviewMode] = useState<'receipt' | 'notification'>('receipt');
  
  // Refs
  const scrollContainerRef = useRef<HTMLDivElement>(null);

  // --- Memoized Values ---
  
  // Get unique notification methods from Column S
  const distinctNotificationMethods = useMemo(() => {
      const methods = new Set<string>();
      customers.forEach(c => {
          if(c.notificationMethod) methods.add(c.notificationMethod.trim());
      });
      return Array.from(methods).sort();
  }, [customers]);

  // --- Effects ---

  useEffect(() => {
    document.documentElement.className = settings.theme === 'dark' ? 'dark' : settings.theme === 'evn' ? 'evn' : '';
    localStorage.setItem('evn_settings', JSON.stringify(settings));
  }, [settings]);

  useEffect(() => {
    // Load data from IDB on mount
    getCustomersFromDB().then(data => {
      setCustomers(data);
    });
  }, []);

  // Filter & Sort Logic
  useEffect(() => {
    let result = [...customers];

    // 1. Filter out paid customers if toggle is off
    if (!settings.showPaidCustomers) {
        result = result.filter(c => {
            const st = (c.status || "").toLowerCase();
            const note = (c.note1 + c.note2).toLowerCase();
            const isPaid = st.includes('đã thu') || note.includes('đã thu');
            return !isPaid;
        });
    }

    // 2. Search (Smart Search)
    if (searchTerm) {
        const lowerTerm = searchTerm.toLowerCase();
        const isNum = /^[0-9]+$/.test(searchTerm);
        const isUpper = searchTerm === searchTerm.toUpperCase() && searchTerm !== searchTerm.toLowerCase();
        
        result = result.filter(c => {
            if (isNum || isUpper) {
                // Exact/Start match for ID
                return c.customerId.startsWith(searchTerm) || c.customerId.includes(searchTerm);
            } else {
                // Relative match for Name (remove tones)
                const nameNoTone = removeVietnameseTones(c.name.toLowerCase());
                const termNoTone = removeVietnameseTones(lowerTerm);
                return nameNoTone.includes(termNoTone) || c.name.toLowerCase().includes(lowerTerm);
            }
        });
    }

    // 3. Filters
    if (filters.bookId) {
        result = result.filter(c => c.bookId.toLowerCase().includes(filters.bookId.toLowerCase()));
    }
    if (filters.date) {
        result = result.filter(c => c.payDate && c.payDate.includes(filters.date));
    }
    if (filters.status !== 'all') {
        result = result.filter(c => {
            const st = (c.status || "").toLowerCase();
            const note = (c.note1 + c.note2).toLowerCase();
            
            if (filters.status === 'paid') return st.includes('đã thu') || note.includes('đã thu');
            if (filters.status === '24h') return st.includes('24h') || note.includes('24h');
            if (filters.status === 'unpaid') {
                 const isPaid = st.includes('đã thu') || note.includes('đã thu');
                 const is24h = st.includes('24h') || note.includes('24h');
                 return !isPaid && !is24h;
            }
            // New filters
            if (filters.status === '1time') return st.includes('1 lần');
            if (filters.status === 'borrow') return st.includes('mượn');
            if (filters.status === 'self') return st.includes('tự đóng');

            return true;
        });
    }

    // Notification Method Filter (Column S - Exact Match with extracted values)
    if (filters.notification) {
        result = result.filter(c => (c.notificationMethod || "").trim() === filters.notification);
    }

    // 4. Sort
    result.sort((a, b) => {
        let valA = a[sortConfig.key as keyof Customer];
        let valB = b[sortConfig.key as keyof Customer];
        
        // Handle numeric sorting for STT if possible
        if (sortConfig.key === 'stt') {
            valA = parseInt(a.stt) || a.stt;
            valB = parseInt(b.stt) || b.stt;
        }

        if (valA < valB) return sortConfig.direction === 'asc' ? -1 : 1;
        if (valA > valB) return sortConfig.direction === 'asc' ? 1 : -1;
        return 0;
    });

    setDisplayCustomers(result);
  }, [customers, searchTerm, filters, sortConfig, settings.showPaidCustomers]);
  
  // Ensure page is valid
  useEffect(() => {
      const maxPage = Math.ceil(displayCustomers.length / settings.itemsPerPage) || 1;
      if (currentPage > maxPage) setCurrentPage(maxPage);
  }, [displayCustomers.length, settings.itemsPerPage]);

  // --- Handlers ---

  const handleFileSelect = async (e: React.ChangeEvent<HTMLInputElement>) => {
    const file = e.target.files?.[0];
    if (!file) return;

    const reader = new FileReader();
    reader.onload = async (evt) => {
      const bstr = evt.target?.result;
      const wb = XLSX.read(bstr, { type: 'binary' });
      setWorkbook(wb);
      setSheetNames(wb.SheetNames);
      setShowImportModal(true);
    };
    reader.readAsBinaryString(file);
    // Reset input
    e.target.value = "";
  };

  const handleImportSync = async (sheetName: string, startRow: number, mapping: MappingConfig) => {
      if (!workbook) return;
      setShowImportModal(false);
      setIsImporting(true);

      // Update settings with new mapping
      setSettings(prev => ({ ...prev, mapping }));

      const ws = workbook.Sheets[sheetName];
      
      // Use range: startRow - 1. 
      // If user types 2 (Row 2), we start at index 1.
      const data = XLSX.utils.sheet_to_json(ws, { header: "A", range: startRow - 1 }); 
      
      const parsedCustomers: Customer[] = data.filter((row: any) => {
        // Basic filter to ensure we aren't reading empty rows
        const debtVal = String(row[mapping.debt] || '').replace(/[^0-9.-]+/g,"");
        if (!debtVal) return false;
        return true;
      }).map((row: any) => ({
        id: String(row[mapping.customerId] || Math.random()),
        stt: String(row[mapping.stt] || ''),
        bookId: String(row[mapping.bookId] || ''),
        customerId: String(row[mapping.customerId] || ''),
        name: String(row[mapping.name] || ''),
        oldName: String(row[mapping.oldName] || ''),
        debt: Number(String(row[mapping.debt] || '0').replace(/[^0-9.-]+/g,"")),
        period: String(row[mapping.period] || ''),
        phone: String(row[mapping.phone] || ''),
        service: String(row[mapping.service] || ''),
        newIndex: String(row[mapping.newIndex] || ''),
        oldIndex: String(row[mapping.oldIndex] || ''),
        consumption: String(row[mapping.consumption] || ''),
        address: String(row[mapping.address] || ''),
        payDate: parseExcelDate(row[mapping.payDate] || ''),
        note1: String(row[mapping.note1] || ''),
        note2: String(row[mapping.note2] || ''),
        loc: String(row[mapping.loc] || ''), 
        status: String(row[mapping.status] || ''),
        paymentStatus: String(row[mapping.paymentStatus] || ''),
        notificationMethod: String(row[mapping.notificationMethod] || ''),
      }));

      await saveCustomersToDB(parsedCustomers);
      setCustomers(parsedCustomers);
      setIsImporting(false);
      
      if (activeTab !== 'search') setActiveTab('search');
  };

  const exportExcel = () => {
      const itemsToExport = selectedIds.size > 0 
        ? customers.filter(c => selectedIds.has(c.id))
        : customers;
        
      const ws = XLSX.utils.json_to_sheet(itemsToExport);
      const wb = XLSX.utils.book_new();
      XLSX.utils.book_append_sheet(wb, ws, "Export");
      XLSX.writeFile(wb, "EVN_Export.xlsx");
  };

  // --- Pagination Logic ---
  const totalPages = Math.ceil(displayCustomers.length / settings.itemsPerPage);
  const paginatedItems = useMemo(() => {
      const start = (currentPage - 1) * settings.itemsPerPage;
      return displayCustomers.slice(start, start + settings.itemsPerPage);
  }, [displayCustomers, currentPage, settings.itemsPerPage]);

  const handlePageChange = (page: number) => {
      if (page < 1 || page > totalPages) return;
      setCurrentPage(page);
      setInputPage(String(page));
      if (scrollContainerRef.current) scrollContainerRef.current.scrollTop = 0;
  };

  const saveCurrentPosition = () => {
      if (scrollContainerRef.current) {
          setSavedPosition({
              page: currentPage,
              scroll: scrollContainerRef.current.scrollTop
          });
          alert("Đã lưu vị trí!");
      }
  };

  const restorePosition = () => {
      if (savedPosition) {
          setCurrentPage(savedPosition.page);
          setInputPage(String(savedPosition.page));
          setTimeout(() => {
              if (scrollContainerRef.current) {
                  scrollContainerRef.current.scrollTop = savedPosition.scroll;
              }
          }, 100);
      }
  };

  // --- Selection Logic ---
  const toggleSelection = (id: string) => {
      const newSet = new Set(selectedIds);
      if (newSet.has(id)) newSet.delete(id);
      else newSet.add(id);
      setSelectedIds(newSet);
  };

  const selectAllPage = () => {
      const newSet = new Set(selectedIds);
      paginatedItems.forEach(c => newSet.add(c.id));
      setSelectedIds(newSet);
  };
  
  const deselectAll = () => setSelectedIds(new Set());

  const selectedTotal = useMemo(() => {
      return customers.filter(c => selectedIds.has(c.id)).reduce((sum, c) => sum + c.debt, 0);
  }, [selectedIds, customers]);

  const speakTotal = () => {
      const text = `Tổng tiền là ${selectedTotal.toLocaleString('vi-VN')} đồng`;
      const msg = new SpeechSynthesisUtterance(text);
      msg.lang = 'vi-VN';
      window.speechSynthesis.speak(msg);
  };

  // --- Print/Image Logic ---
  const generateImage = async (elementId: string) => {
      const element = document.getElementById(elementId);
      if (!element) return;
      const canvas = await html2canvas(element, { scale: 3, backgroundColor: '#ffffff' });
      const link = document.createElement('a');
      link.download = `EVN_${Date.now()}.png`;
      link.href = canvas.toDataURL("image/png");
      link.click();
  };

  // --- Renders ---

  const renderPagination = () => (
      <div className="flex flex-col gap-2 p-2 bg-white dark:bg-gray-800 rounded-lg shadow mt-2">
          {/* Selection Actions Fixed with Pagination */}
          {isSelectionMode && (
              <div className="flex gap-2 overflow-x-auto py-1 border-b pb-2 mb-1">
                  <button onClick={selectAllPage} className="px-3 py-1 bg-gray-200 rounded text-xs whitespace-nowrap">Chọn trang này</button>
                  <button onClick={deselectAll} className="px-3 py-1 bg-gray-200 rounded text-xs whitespace-nowrap">Bỏ chọn</button>
                  <button onClick={exportExcel} className="px-3 py-1 bg-green-100 text-green-700 rounded text-xs whitespace-nowrap"><Table className="inline w-3 h-3 mr-1"/>Excel</button>
                  <button onClick={() => setShowSummaryModal(true)} className="px-3 py-1 bg-purple-100 text-purple-700 rounded text-xs whitespace-nowrap"><FileText className="inline w-3 h-3 mr-1"/>Tổng hợp</button>
              </div>
          )}

          <div className="flex justify-between items-center">
            <button onClick={() => handlePageChange(currentPage - 1)} disabled={currentPage === 1} className="p-2 disabled:opacity-50"><ChevronDown className="rotate-90" /></button>
            <div className="flex items-center gap-2">
                <span>Trang</span>
                <input 
                    type="number" 
                    value={inputPage} 
                    onChange={(e) => setInputPage(e.target.value)}
                    onKeyDown={(e) => e.key === 'Enter' && handlePageChange(Number(inputPage))}
                    className="w-12 p-1 border rounded text-center text-black"
                />
                <span>/ {totalPages}</span>
                <button onClick={() => handlePageChange(Number(inputPage))} className="bg-blue-500 text-white px-2 py-1 rounded text-xs">Go</button>
            </div>
            <button onClick={() => handlePageChange(currentPage + 1)} disabled={currentPage === totalPages} className="p-2 disabled:opacity-50"><ChevronDown className="-rotate-90" /></button>
          </div>
      </div>
  );

  const renderCard = (item: Customer) => {
    const st = (item.status || "").toLowerCase();
    const note = (item.note1 + item.note2).toLowerCase();
    const payStatus = (item.paymentStatus || "").toUpperCase();
    
    // Status Badge Logic
    let statusText = item.status || item.note1 || item.note2 || "Chưa thu";
    let statusColor = "text-red-500 bg-red-50";

    if (st.includes('24h') || note.includes('24h')) {
        statusColor = "text-yellow-600 bg-yellow-100 animate-blink";
    } else if (st.includes('đã thu') || note.includes('đã thu')) {
        statusColor = "text-green-600 bg-green-100";
    } else if (st.includes('mượn')) {
        statusColor = "text-purple-600 bg-purple-100";
    } else if (st.includes('1 lần')) {
        statusColor = "text-blue-600 bg-blue-100";
    } else if (st.includes('tự đóng')) {
        statusColor = "text-gray-600 bg-gray-100";
    }

    // Name Color Logic
    let nameColorClass = ""; // Default
    if (payStatus === 'TC') {
        nameColorClass = "text-yellow-500";
    } else if (st.includes('đã thu')) {
        nameColorClass = "text-green-600";
    } else if (st.includes('1 lần')) {
        nameColorClass = "text-pink-600"; // Dark pink
    } else if (st.includes('24h')) {
        nameColorClass = "text-red-600";
    } else if (st.includes('mượn')) {
        nameColorClass = "text-lime-500"; // Xanh lá chuối
    }

    // Copy text formats
    const bookId3 = item.bookId.slice(-3);
    const copyText1 = `${bookId3} ${item.name} ${item.customerId}`;
    const copyText2 = `${item.customerId}\n${item.name} ${bookId3}`;

    return (
      <div key={item.id} className="neu-flat p-4 mb-4 rounded-xl dark:text-gray-200 relative">
        <div className="flex justify-between items-start">
           <div className="flex items-center gap-2">
               {isSelectionMode && (
                   <button onClick={() => toggleSelection(item.id)}>
                       {selectedIds.has(item.id) ? <CheckSquare className="text-blue-500"/> : <Square />}
                   </button>
               )}
               <div>
                  <h3 className={`font-bold text-lg ${nameColorClass}`}>{item.name}</h3>
                  {item.oldName && item.oldName !== item.name && (
                    <p className="text-sm italic text-gray-500">({item.oldName})</p>
                  )}
               </div>
           </div>
           <span className={`font-bold text-xs px-2 py-1 rounded-full ${statusColor}`}>{statusText}</span>
        </div>

        <div className="grid grid-cols-2 gap-2 mt-2 text-sm">
           <p><span className="font-semibold">Mã KH:</span> 
             <span 
                onClick={() => { navigator.clipboard.writeText(item.customerId); alert("Đã sao chép mã KH!"); }}
                className="cursor-pointer hover:text-blue-500 active:text-blue-700 ml-1 text-blue-600 font-bold"
                title="Nhấn để sao chép"
             >
                {item.customerId}
             </span>
           </p>
           <p><span className="font-semibold">Mã Quyển:</span> {item.bookId}</p>
           <p><span className="font-semibold">Tiền:</span> <span className="text-blue-600 font-bold">{formatCurrency(item.debt, settings.roundingIncrement)}</span></p>
           <p><span className="font-semibold">Kỳ:</span> {formatPeriod(item.period)}</p>
        </div>

        {/* Action Buttons */}
        <div className="flex flex-wrap gap-3 mt-4 justify-end items-center">
           {(item.loc || item.address) && (
               <button onClick={() => {
                   if(item.loc) {
                       window.open(item.loc, '_blank');
                   } else {
                       window.open(`https://www.google.com/maps/search/?api=1&query=${encodeURIComponent(item.address)}`, '_blank');
                   }
               }} className="p-2 rounded-full neu-pressed text-blue-500"><MapPin size={18}/></button>
           )}
           
           {item.phone && (
               <button onClick={() => window.open(`tel:${item.phone}`)} className="p-2 rounded-full neu-pressed text-green-500"><Phone size={18}/></button>
           )}
           
           <div className="relative">
                <button onClick={() => setCopyMenuId(copyMenuId === item.id ? null : item.id)} className="p-2 rounded-full neu-pressed text-gray-600 dark:text-gray-300">
                    <Copy size={18}/>
                </button>
                {copyMenuId === item.id && (
                    <div className="absolute bottom-full right-0 mb-2 w-64 bg-white dark:bg-gray-800 shadow-xl rounded-lg border border-gray-200 dark:border-gray-700 p-2 z-20 flex flex-col gap-2">
                        <button onClick={() => { navigator.clipboard.writeText(copyText1); setCopyMenuId(null); }} className="text-left text-xs p-2 hover:bg-gray-100 dark:hover:bg-gray-700 rounded">
                            1. {copyText1}
                        </button>
                        <button onClick={() => { navigator.clipboard.writeText(copyText2); setCopyMenuId(null); }} className="text-left text-xs p-2 hover:bg-gray-100 dark:hover:bg-gray-700 rounded whitespace-pre-wrap">
                            2. {copyText2.replace('\n', ' ↵ ')}
                        </button>
                    </div>
                )}
           </div>

           <button onClick={() => {
               setPreviewCustomer(item);
               setPreviewMode('notification');
           }} className="p-2 rounded-full neu-pressed text-purple-500"><Eye size={18}/></button>
           
           <button onClick={() => {
               setPreviewCustomer(item);
               setPreviewMode('receipt');
           }} className="p-2 rounded-full neu-pressed text-orange-500"><Printer size={18}/></button>
        </div>
      </div>
    );
  };

  return (
    <div className="h-screen flex flex-col overflow-hidden">
       {/* Top Bar */}
       <div className="p-4 neu-flat z-10 flex justify-between items-center">
          <div className="flex gap-2 items-center">
            <h1 className="font-bold text-xl dark:text-blue-400">EVN Lookup</h1>
            {savedPosition && (
                <button onClick={restorePosition} className="p-2 bg-yellow-100 rounded-full text-yellow-700 shadow animate-bounce">
                    <RotateCcw size={16}/>
                </button>
            )}
          </div>
          <div className="flex gap-2">
             <button onClick={() => setIsSelectionMode(!isSelectionMode)} className={`p-2 rounded ${isSelectionMode ? 'bg-blue-100 text-blue-600' : ''}`}><CheckSquare size={20}/></button>
             <button onClick={saveCurrentPosition} className="p-2 rounded"><Save size={20}/></button>
             <button onClick={() => setActiveTab(activeTab === 'stats' ? 'search' : 'stats')} className={`p-2 rounded ${activeTab === 'stats' ? 'bg-blue-500 text-white' : ''}`}>
                 <PieChartIcon size={20}/>
             </button>
             <button onClick={() => setActiveTab(activeTab === 'settings' ? 'search' : 'settings')} className={`p-2 rounded ${activeTab === 'settings' ? 'bg-blue-500 text-white' : ''}`}>
                <Settings size={20}/>
             </button>
          </div>
       </div>

       {/* Main Content */}
       <div className="flex-1 overflow-hidden bg-gray-100 dark:bg-gray-900 relative">
          {activeTab === 'search' && (
              <div className="h-full flex flex-col">
                 {/* Search & Filters */}
                 <div className="p-4 pb-2">
                    <div className="relative">
                        <Search className="absolute left-3 top-3 text-gray-400" size={20}/>
                        <input 
                          type="text" 
                          className="w-full pl-10 p-3 rounded-xl neu-pressed outline-none dark:bg-gray-800 dark:text-white"
                          placeholder="Tìm tên, mã KH, sđt..."
                          value={searchTerm}
                          onChange={e => setSearchTerm(e.target.value)}
                        />
                        <button onClick={() => setShowFilterPanel(!showFilterPanel)} className="absolute right-3 top-3 text-gray-500"><Filter size={20}/></button>
                    </div>
                    
                    {/* Collapsible Filter Panel */}
                    {showFilterPanel && (
                        <div className="mt-2 p-3 bg-white dark:bg-gray-800 rounded-xl shadow grid grid-cols-2 gap-2 text-sm">
                             <input type="text" placeholder="Mã Quyển" value={filters.bookId} onChange={e => setFilters({...filters, bookId: e.target.value})} className="p-2 border rounded"/>
                             <input type="text" placeholder="Ngày thu (dd/mm)" value={filters.date} onChange={e => setFilters({...filters, date: e.target.value})} className="p-2 border rounded"/>
                             
                             <select value={filters.notification} onChange={e => setFilters({...filters, notification: e.target.value})} className="col-span-2 p-2 border rounded">
                                 <option value="">Tất cả HT Thông báo</option>
                                 {distinctNotificationMethods.map(m => (
                                     <option key={m} value={m}>{m}</option>
                                 ))}
                             </select>

                             <div className="col-span-2 flex gap-2">
                                 <select value={filters.status} onChange={e => setFilters({...filters, status: e.target.value})} className="flex-1 p-2 border rounded">
                                     <option value="all">Tất cả Bộ lọc thu</option>
                                     <option value="paid">Đã thu</option>
                                     <option value="unpaid">Chưa thu</option>
                                     <option value="24h">Cảnh báo 24h</option>
                                     <option value="1time">1 lần</option>
                                     <option value="borrow">Mượn</option>
                                     <option value="self">Tự đóng</option>
                                 </select>
                                 <button onClick={() => setSortConfig({key: 'stt', direction: sortConfig.direction === 'asc' ? 'desc' : 'asc'})} className="p-2 border rounded flex items-center justify-center gap-1">
                                     <SortAsc size={14}/> Sắp xếp STT
                                 </button>
                             </div>
                        </div>
                    )}
                    
                    {renderPagination()}
                 </div>

                 {/* List */}
                 <div ref={scrollContainerRef} className="flex-1 overflow-y-auto p-4 pt-0 hide-scrollbar">
                    {paginatedItems.length === 0 ? (
                        <div className="text-center text-gray-500 mt-10">
                           <Database size={48} className="mx-auto mb-2 opacity-50"/>
                           <p>Chưa có dữ liệu</p>
                           <label className="mt-4 inline-block bg-blue-500 text-white px-4 py-2 rounded-lg cursor-pointer">
                              <Upload className="inline mr-2" size={18}/> Nhập Excel
                              <input type="file" onChange={handleFileSelect} className="hidden" accept=".xlsx, .xls" />
                           </label>
                        </div>
                    ) : (
                        <>
                          {/* Reload Button when list is not empty */}
                          <div className="flex justify-end mb-2">
                               <label className="text-xs text-blue-500 cursor-pointer flex items-center gap-1">
                                  <RefreshCw size={12}/> Tải lại File
                                  <input type="file" onChange={handleFileSelect} className="hidden" accept=".xlsx, .xls" />
                               </label>
                          </div>
                          
                          {paginatedItems.map(renderCard)}
                          {renderPagination()}
                        </>
                    )}
                 </div>
                 
                 {/* Selection Footer */}
                 {isSelectionMode && selectedIds.size > 0 && (
                     <div className="p-4 bg-white dark:bg-gray-800 shadow-lg border-t flex justify-between items-center">
                         <div>
                             <p className="text-xs text-gray-500">Đã chọn: {selectedIds.size}</p>
                             <p className="font-bold text-blue-600">{formatCurrency(selectedTotal, settings.roundingIncrement)}</p>
                         </div>
                         <button onClick={speakTotal} className="p-3 bg-blue-100 rounded-full text-blue-600"><Volume2/></button>
                     </div>
                 )}
              </div>
          )}

          {activeTab === 'stats' && (
             <StatisticsSection customers={customers} roundingIncrement={settings.roundingIncrement} />
          )}

          {activeTab === 'settings' && (
              // Settings Tab
              <div className="h-full overflow-y-auto p-4">
                  <div className="flex items-center gap-2 mb-6">
                    <button onClick={() => setActiveTab('search')} className="p-1 rounded hover:bg-gray-200"><ArrowLeft/></button>
                    <h2 className="text-2xl font-bold dark:text-white">Cài đặt</h2>
                  </div>
                  
                  {/* Theme */}
                  <div className="neu-pressed p-4 rounded-xl mb-4">
                      <h3 className="font-bold mb-3 dark:text-gray-200">Giao diện</h3>
                      <div className="flex gap-2">
                          {['light', 'dark', 'evn'].map(t => (
                              <button 
                                key={t}
                                onClick={() => setSettings({...settings, theme: t as Theme})}
                                className={`flex-1 p-3 rounded-lg capitalize ${settings.theme === t ? 'bg-blue-500 text-white' : 'bg-gray-200 dark:bg-gray-700'}`}
                              >
                                  {t}
                              </button>
                          ))}
                      </div>
                  </div>

                  {/* Import/Export Settings (Basic) */}
                  <div className="neu-pressed p-4 rounded-xl mb-4">
                      <h3 className="font-bold mb-3 dark:text-gray-200">Dữ liệu & Cấu hình</h3>
                      
                      {/* Paid Customers Toggle */}
                      <div className="flex items-center justify-between mb-4 p-2 bg-gray-100 dark:bg-gray-800 rounded">
                          <span className="text-sm font-medium dark:text-gray-300">Hiển thị khách đã thu</span>
                          <button 
                            onClick={() => setSettings({...settings, showPaidCustomers: !settings.showPaidCustomers})}
                            className={`p-2 rounded-full ${settings.showPaidCustomers ? 'text-green-500 bg-green-100' : 'text-gray-400 bg-gray-200'}`}
                          >
                              {settings.showPaidCustomers ? <ToggleRight size={28}/> : <ToggleLeft size={28}/>}
                          </button>
                      </div>

                      {/* Rounding Settings */}
                      <div className="mb-4">
                         <label className="block text-sm font-bold mb-1 dark:text-gray-300">Đơn vị làm tròn (VND)</label>
                         <input 
                           type="number" 
                           value={settings.roundingIncrement} 
                           onChange={e => setSettings({...settings, roundingIncrement: Number(e.target.value)})}
                           className="w-full p-2 border rounded"
                           placeholder="Ví dụ: 1000"
                         />
                         <p className="text-xs text-gray-500 mt-1">Nhập 1 để giữ nguyên giá trị. Nhập 1000 để làm tròn đến hàng nghìn.</p>
                      </div>

                      <div className="flex gap-2">
                         <button onClick={() => {
                             const blob = new Blob([JSON.stringify(settings)], {type: 'application/json'});
                             const url = URL.createObjectURL(blob);
                             const a = document.createElement('a');
                             a.href = url;
                             a.download = 'evn_settings.json';
                             a.click();
                         }} className="flex-1 p-2 bg-gray-200 rounded text-sm">Sao lưu Cài đặt</button>
                         
                         <label className="flex-1 p-2 bg-gray-200 rounded text-sm text-center cursor-pointer">
                             Khôi phục
                             <input type="file" className="hidden" onChange={(e) => {
                                 const file = e.target.files?.[0];
                                 if(file) {
                                     const reader = new FileReader();
                                     reader.onload = (ev) => {
                                         try {
                                            setSettings(JSON.parse(ev.target?.result as string));
                                            alert("Đã khôi phục cài đặt!");
                                         } catch(err) { alert("File lỗi!"); }
                                     }
                                     reader.readAsText(file);
                                 }
                             }}/>
                         </label>
                      </div>
                  </div>

                  {/* Template Settings */}
                  <SettingsSection 
                    title="Cấu hình Thông báo (Zalo)" 
                    config={settings.billConfig}
                    onChange={(newConfig) => setSettings({...settings, billConfig: newConfig})}
                  />
                  
                  <SettingsSection 
                    title="Cấu hình Hoá đơn (In nhiệt)" 
                    config={settings.receiptConfig}
                    onChange={(newConfig) => setSettings({...settings, receiptConfig: newConfig})}
                  />

              </div>
          )}
       </div>

       {/* Modals */}
       <Modal isOpen={!!previewCustomer} onClose={() => setPreviewCustomer(null)} title={previewMode === 'receipt' ? 'Hoá đơn thanh toán' : 'Thông báo tiền điện'}>
            <div className="flex flex-col items-center">
                 {previewMode === 'receipt' ? (
                     <ReceiptTemplate 
                        customer={previewCustomer} 
                        config={settings.receiptConfig} 
                        roundingIncrement={settings.roundingIncrement}
                     />
                 ) : (
                     previewCustomer && <NotificationTemplate customer={previewCustomer} config={settings.billConfig} />
                 )}
                 <button 
                   onClick={() => generateImage(previewMode === 'receipt' ? 'receipt-print-area' : 'notification-print-area')}
                   className="mt-4 w-full bg-blue-600 text-white py-3 rounded-xl font-bold shadow-lg flex justify-center gap-2"
                 >
                    <Download /> Tải ảnh
                 </button>
            </div>
       </Modal>

       <Modal isOpen={showSummaryModal} onClose={() => setShowSummaryModal(false)} title="Tổng hợp thu">
            <div className="flex flex-col items-center">
                 {/* Use Receipt Template in Summary Mode */}
                 <ReceiptTemplate 
                    customer={null} 
                    config={settings.receiptConfig}
                    isSummary={true}
                    summaryTotal={selectedTotal}
                    summaryList={customers.filter(c => selectedIds.has(c.id))}
                    roundingIncrement={settings.roundingIncrement}
                 />
                 <button 
                   onClick={() => generateImage('receipt-print-area')}
                   className="mt-4 w-full bg-blue-600 text-white py-3 rounded-xl font-bold shadow-lg flex justify-center gap-2"
                 >
                    <Download /> Tải ảnh Tổng hợp
                 </button>
            </div>
       </Modal>

       <ImportConfigModal 
          isOpen={showImportModal}
          onClose={() => setShowImportModal(false)}
          sheetNames={sheetNames}
          onSync={handleImportSync}
       />
    </div>
  );
};

const root = createRoot(document.getElementById("root")!);
root.render(<App />);
