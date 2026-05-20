import React, { useState, useRef } from 'react';
import {
  Boxes,
  Layers,
  Link as LinkIcon,
  Upload,
  Download,
  CheckCircle2,
  XCircle,
  AlertTriangle,
  RotateCcw,
  Sparkles,
  Search,
  ChevronDown,
  ChevronRight,
  FileSpreadsheet,
  Clock,
  Info,
  Building,
  AlertCircle,
  RefreshCw
} from 'lucide-react';
import { AppState, SuccessRow, IgnoredRow, NotFoundRow, ComboComponent } from './types';
import {
  readFileAsArrayBuffer,
  parseMultiInventoryToMaps,
  parseComboMapFromWorkbook,
  processFileReconciliation,
  cleanValue,
  exportSuccessRowsToExcel,
  exportIgnoredRowsToExcel,
  exportNotFoundRowsToExcel
} from './utils/excel';

export default function App() {
  const [state, setState] = useState<AppState>({
    shopeeRaw: null,
    shopeeFileName: '',
    inventoryMapHN: new Map(),
    inventoryMapHCM: new Map(),
    comboMap: new Map(),
    filesLoaded: {
      shopee: false,
      inventory: false,
      combo: false
    },
    inventoryFileCount: 0,
    comboFileCount: 0,
    finalBlobUrl: null,
    finalFileName: '',
    stats: {
      totalRows: 0,
      hnMatched: 0,
      hcmMatched: 0,
      unmatched: 0
    },
    successRows: [],
    ignoredRows: [],
    notFoundRows: []
  });

  const [shopeeFileSize, setShopeeFileSize] = useState<string>('');
  const [inventoryFiles, setInventoryFiles] = useState<Array<{ name: string; size: string; hnCount: number; hcmCount: number }>>([]);
  const [comboFiles, setComboFiles] = useState<Array<{ name: string; size: string; count: number }>>([]);
  const [activeTab, setActiveTab] = useState<'success' | 'ignored' | 'notFound'>('success');
  const [searchQuery, setSearchQuery] = useState<string>('');
  const [filterProductType, setFilterProductType] = useState<'all' | 'retail' | 'combo'>('all');
  const [expandedRows, setExpandedRows] = useState<Record<string, boolean>>({});
  const [errorMessage, setErrorMessage] = useState<string>('');
  const [successMessage, setSuccessMessage] = useState<string>('');
  const [isProcessing, setIsProcessing] = useState<boolean>(false);

  const shopeeInputRef = useRef<HTMLInputElement>(null);
  const inventoryInputRef = useRef<HTMLInputElement>(null);
  const comboInputRef = useRef<HTMLInputElement>(null);
  
  // Ref to hold empty combo counter across file uploads
  const emptyComboCounterRef = useRef<{ counter: number }>({ counter: 0 });

  const formatFileSize = (bytes: number): string => {
    if (bytes === 0) return '0 Bytes';
    const k = 1024;
    const sizes = ['Bytes', 'KB', 'MB'];
    const i = Math.floor(Math.log(bytes) / Math.log(k));
    return parseFloat((bytes / Math.pow(k, i)).toFixed(2)) + ' ' + sizes[i];
  };

  const handleReset = () => {
    if (state.finalBlobUrl) {
      URL.revokeObjectURL(state.finalBlobUrl);
    }
    setState({
      shopeeRaw: null,
      shopeeFileName: '',
      inventoryMapHN: new Map(),
      inventoryMapHCM: new Map(),
      comboMap: new Map(),
      filesLoaded: {
        shopee: false,
        inventory: false,
        combo: false
      },
      inventoryFileCount: 0,
      comboFileCount: 0,
      finalBlobUrl: null,
      finalFileName: '',
      stats: {
        totalRows: 0,
        hnMatched: 0,
        hcmMatched: 0,
        unmatched: 0
      },
      successRows: [],
      ignoredRows: [],
      notFoundRows: []
    });
    setShopeeFileSize('');
    setInventoryFiles([]);
    setComboFiles([]);
    setActiveTab('success');
    setSearchQuery('');
    setFilterProductType('all');
    setExpandedRows({});
    setErrorMessage('');
    setSuccessMessage('');
    emptyComboCounterRef.current = { counter: 0 };

    if (shopeeInputRef.current) shopeeInputRef.current.value = '';
    if (inventoryInputRef.current) inventoryInputRef.current.value = '';
    if (comboInputRef.current) comboInputRef.current.value = '';
  };

  const handleShopeeUpload = async (e: React.ChangeEvent<HTMLInputElement>) => {
    const file = e.target.files?.[0];
    if (!file) return;

    setErrorMessage('');
    setSuccessMessage('');

    try {
      const buffer = await readFileAsArrayBuffer(file);
      // Validate is a Shopee template sheet
      const XLSX = await import('xlsx');
      const workbook = XLSX.read(buffer, { type: 'array' });
      const ws = workbook.Sheets[workbook.SheetNames[0]];
      const cellA1 = ws['A1'] ? String(ws['A1'].v).trim() : '';
      const cellB1 = ws['B1'] ? String(ws['B1'].v).trim() : '';
      
      if (cellA1 !== 'et_title_product_id' && cellB1 !== 'et_title_product_name') {
        throw new Error("Tệp không đúng định dạng Mass Update kho hàng Shopee!");
      }

      const range = XLSX.utils.decode_range(ws['!ref'] || 'A1');
      const rowsCount = Math.max(0, range.e.r - 5);

      setState(prev => ({
        ...prev,
        shopeeRaw: buffer,
        shopeeFileName: file.name,
        filesLoaded: {
          ...prev.filesLoaded,
          shopee: true
        },
        stats: {
          ...prev.stats,
          totalRows: rowsCount
        }
      }));
      setShopeeFileSize(formatFileSize(file.size));
      setSuccessMessage('Đã tải và xác thực file Shopee Mass Update thành công!');
    } catch (err: any) {
      if (shopeeInputRef.current) shopeeInputRef.current.value = '';
      setErrorMessage(err.message || 'Lỗi không xác định khi đọc file Shopee.');
    }
  };

  const handleInventoryUpload = async (e: React.ChangeEvent<HTMLInputElement>) => {
    const files = e.target.files;
    if (!files || files.length === 0) return;

    setErrorMessage('');
    setSuccessMessage('');

    const newInventoryFiles = [...inventoryFiles];
    const newHNMap = new Map(state.inventoryMapHN);
    const newHCMMap = new Map(state.inventoryMapHCM);

    for (let i = 0; i < files.length; i++) {
      const file = files[i];
      try {
        const buffer = await readFileAsArrayBuffer(file);
        const result = await parseMultiInventoryToMaps(buffer, file.name);

        for (const [sku, qty] of result.hnData.entries()) {
          newHNMap.set(sku, qty);
        }
        for (const [sku, qty] of result.hcmData.entries()) {
          newHCMMap.set(sku, qty);
        }

        newInventoryFiles.push({
          name: file.name,
          size: formatFileSize(file.size),
          hnCount: result.hnData.size,
          hcmCount: result.hcmData.size
        });
      } catch (err: any) {
        setErrorMessage(`Lỗi phân tích file tồn kho "${file.name}": ${err.message}`);
      }
    }

    setState(prev => ({
      ...prev,
      inventoryMapHN: newHNMap,
      inventoryMapHCM: newHCMMap,
      inventoryFileCount: newInventoryFiles.length,
      filesLoaded: {
        ...prev.filesLoaded,
        inventory: newInventoryFiles.length > 0
      }
    }));
    setInventoryFiles(newInventoryFiles);
    if (newInventoryFiles.length > 0) {
      setSuccessMessage(`Đã nạp thành công các file tồn kho! Tổng số lượng SKU HN: ${newHNMap.size}, SG: ${newHCMMap.size}`);
    }
  };

  const handleComboUpload = async (e: React.ChangeEvent<HTMLInputElement>) => {
    const files = e.target.files;
    if (!files || files.length === 0) return;

    setErrorMessage('');
    setSuccessMessage('');

    const newComboFiles = [...comboFiles];
    const newComboMap = new Map<string, ComboComponent[]>(state.comboMap);

    for (let i = 0; i < files.length; i++) {
      const file = files[i];
      try {
        const buffer = await readFileAsArrayBuffer(file);
        // Requirement: "nếu cột H ở file salework trống thì ghi nhận là 1 combo theo số thứ tự, dùng logic này lên tất cả các tab nhỏ"
        const count = await parseComboMapFromWorkbook(buffer, newComboMap, emptyComboCounterRef.current);

        newComboFiles.push({
          name: file.name,
          size: formatFileSize(file.size),
          count: count
        });
      } catch (err: any) {
        setErrorMessage(`Lỗi phân tích file combo "${file.name}": ${err.message}`);
      }
    }

    setState(prev => ({
      ...prev,
      comboMap: newComboMap,
      comboFileCount: newComboFiles.length,
      filesLoaded: {
        ...prev.filesLoaded,
        combo: newComboMap.size > 0
      }
    }));
    setComboFiles(newComboFiles);
    if (newComboFiles.length > 0) {
      setSuccessMessage(`Đã nạp thành công các file Combo! Tổng cộng ${newComboMap.size} mã phân loại đã được ánh xạ.`);
    }
  };

  const handleProcessReconciliation = () => {
    if (!state.shopeeRaw) {
      setErrorMessage("Vui lòng tải lên file Mass Update của Shopee (Bước 1) trước!");
      return;
    }
    
    // We should allow running even if combo or inventory is empty, but we warn. 
    // Wait, the logic handles missing elements gracefully by assigning stock values or flagging errors.

    setIsProcessing(true);
    setErrorMessage('');
    setSuccessMessage('');

    setTimeout(() => {
      try {
        const result = processFileReconciliation(state);
        
        const blob = new Blob([result.updatedWorkbook], { type: "application/octet-stream" });
        const blobUrl = URL.createObjectURL(blob);
        const finalName = `Mass_Update_Stock_Final_${new Date().toISOString().slice(0,10)}_${Math.floor(Math.random() * 1000)}.xlsx`;

        setState(prev => ({
          ...prev,
          finalBlobUrl: blobUrl,
          finalFileName: finalName,
          stats: result.stats,
          successRows: result.successRows,
          ignoredRows: result.ignoredRows,
          notFoundRows: result.notFoundRows
        }));

        setSuccessMessage(`Đồng bộ tồn kho hoàn tất! Đã cập nhật ${result.stats.hnMatched} dòng HN và ${result.stats.hcmMatched} dòng SG.`);
        setExpandedRows({});
        setActiveTab('success');
      } catch (err: any) {
        setErrorMessage(`Lỗi hệ thống đồng bộ: ${err.message}`);
      } finally {
        setIsProcessing(false);
      }
    }, 400);
  };

  const handleDownload = () => {
    if (!state.finalBlobUrl) return;
    const link = document.createElement('a');
    link.href = state.finalBlobUrl;
    link.download = state.finalFileName;
    document.body.appendChild(link);
    link.click();
    document.body.removeChild(link);
  };

  const handleDownloadSuccessExcel = () => {
    if (state.successRows.length === 0) return;
    try {
      const arrayBuffer = exportSuccessRowsToExcel(state.successRows);
      const blob = new Blob([arrayBuffer], { type: "application/octet-stream" });
      const url = URL.createObjectURL(blob);
      const link = document.createElement('a');
      link.href = url;
      link.download = `Danh_Sach_Dong_Bo_Thanh_Cong_${new Date().toISOString().slice(0,10)}.xlsx`;
      document.body.appendChild(link);
      link.click();
      document.body.removeChild(link);
      URL.revokeObjectURL(url);
    } catch (err: any) {
      setErrorMessage(`Lỗi tải xuống danh sách đồng bộ: ${err.message}`);
    }
  };

  const handleDownloadIgnoredExcel = () => {
    if (state.ignoredRows.length === 0) return;
    try {
      const arrayBuffer = exportIgnoredRowsToExcel(state.ignoredRows);
      const blob = new Blob([arrayBuffer], { type: "application/octet-stream" });
      const url = URL.createObjectURL(blob);
      const link = document.createElement('a');
      link.href = url;
      link.download = `Danh_Sach_Bo_Qua_${new Date().toISOString().slice(0,10)}.xlsx`;
      document.body.appendChild(link);
      link.click();
      document.body.removeChild(link);
      URL.revokeObjectURL(url);
    } catch (err: any) {
      setErrorMessage(`Lỗi tải xuống danh sách bỏ qua: ${err.message}`);
    }
  };

  const handleDownloadNotFoundExcel = () => {
    if (state.notFoundRows.length === 0) return;
    try {
      const arrayBuffer = exportNotFoundRowsToExcel(state.notFoundRows);
      const blob = new Blob([arrayBuffer], { type: "application/octet-stream" });
      const url = URL.createObjectURL(blob);
      const link = document.createElement('a');
      link.href = url;
      link.download = `Danh_Sach_Loi_Thieu_Ton_${new Date().toISOString().slice(0,10)}.xlsx`;
      document.body.appendChild(link);
      link.click();
      document.body.removeChild(link);
      URL.revokeObjectURL(url);
    } catch (err: any) {
      setErrorMessage(`Lỗi tải xuống danh sách lỗi/thiều tồn: ${err.message}`);
    }
  };

  const toggleRowExpanded = (id: string) => {
    setExpandedRows(prev => ({
      ...prev,
      [id]: !prev[id]
    }));
  };

  // Filtration logic
  const getFilteredSuccess = () => {
    return state.successRows.filter(row => {
      const matchText = searchQuery === '' || 
        row.name.toLowerCase().includes(searchQuery.toLowerCase()) || 
        row.sku.toLowerCase().includes(searchQuery.toLowerCase());
      
      const matchType = filterProductType === 'all' || 
        (filterProductType === 'retail' && row.typeLabel === 'Lẻ') || 
        (filterProductType === 'combo' && row.typeLabel === 'Combo');

      return matchText && matchType;
    });
  };

  const getFilteredIgnored = () => {
    return state.ignoredRows.filter(row => {
      const matchText = searchQuery === '' || 
        row.name.toLowerCase().includes(searchQuery.toLowerCase()) ||
        (row.reason && row.reason.toLowerCase().includes(searchQuery.toLowerCase()));
      
      const matchType = filterProductType === 'all' || filterProductType === 'combo'; // Ignored is only combos missing formula
      
      return matchText && matchType;
    });
  };

  const getFilteredNotFound = () => {
    return state.notFoundRows.filter(row => {
      const matchText = searchQuery === '' || 
        row.name.toLowerCase().includes(searchQuery.toLowerCase()) || 
        row.sku.toLowerCase().includes(searchQuery.toLowerCase()) ||
        row.warning.toLowerCase().includes(searchQuery.toLowerCase());
      
      const matchType = filterProductType === 'all' || 
        (filterProductType === 'retail' && row.typeLabel === 'Lẻ') || 
        (filterProductType === 'combo' && row.typeLabel === 'Combo');

      return matchText && matchType;
    });
  };

  const filteredSuccess = getFilteredSuccess();
  const filteredIgnored = getFilteredIgnored();
  const filteredNotFound = getFilteredNotFound();

  return (
    <div className="bg-slate-900 text-slate-100 h-screen w-screen overflow-hidden flex flex-col font-sans">
      
      {/* Header */}
      <header className="bg-slate-950 border-b border-slate-800 px-6 py-4 flex items-center justify-between shrink-0 shadow-md">
        <div className="flex items-center space-x-3.5">
          <div className="bg-gradient-to-br from-orange-500 to-amber-500 text-white p-2.5 rounded-xl shadow-lg shadow-orange-500/10 flex items-center justify-center">
            <Boxes className="h-6 w-6" />
          </div>
          <div>
            <h1 className="text-lg font-bold tracking-tight bg-gradient-to-r from-orange-400 via-amber-300 to-yellow-400 bg-clip-text text-transparent uppercase">
              TOOLS UPDATE TỒN KHO SHOPEE
            </h1>
            <p className="text-[11px] text-slate-400 font-medium tracking-wide flex items-center">
              <Building className="h-3 w-3 mr-1 text-orange-400" /> Hệ thống tính toán linh hoạt & phân tích đa kho (HN, SG)
            </p>
          </div>
        </div>
        
        <div className="flex items-center space-x-4">
          <span className="inline-flex items-center px-3 py-1.5 rounded-full text-xs font-semibold bg-emerald-500/10 text-emerald-400 border border-emerald-500/20 shadow-sm">
            <span className="w-1.5 h-1.5 mr-2 rounded-full bg-emerald-400 animate-pulse"></span> Sẵn sàng xử lý
          </span>
          { (state.filesLoaded.shopee || state.filesLoaded.inventory || state.filesLoaded.combo) && (
            <button
              onClick={handleReset}
              className="flex items-center space-x-1.5 px-3 py-1.5 rounded-lg border border-slate-800 hover:border-slate-700 bg-slate-900/60 hover:bg-slate-900 text-slate-400 hover:text-slate-100 text-xs font-medium cursor-pointer transition-all duration-200"
              title="Làm mới lại toàn bộ hệ thống"
            >
              <RotateCcw className="h-3.5 w-3.5" />
              <span>Reset</span>
            </button>
          )}
        </div>
      </header>

      {/* Main Grid */}
      <main className="flex-1 grid grid-cols-1 lg:grid-cols-12 gap-0 overflow-hidden w-full">
        
        {/* Left Control Column */}
        <section className="lg:col-span-4 bg-slate-900 border-r border-slate-800 flex flex-col h-full overflow-hidden">
          
          <div className="p-4 border-b border-slate-800/60 shrink-0 bg-slate-950/20 flex items-center justify-between">
            <h2 className="text-xs font-bold tracking-wider text-slate-400 uppercase flex items-center">
              <Upload className="mr-2 h-4 w-4 text-orange-500" /> Cấu hình & Nạp Dữ Liệu
            </h2>
          </div>

          <div className="flex-1 overflow-y-auto p-4 space-y-4 dark-scrollbar">
            
            {/* Step 1: Shopee File */}
            <div className={`group relative bg-slate-850 border rounded-xl p-4 transition-all duration-300 ${state.filesLoaded.shopee ? 'border-emerald-500/30 bg-emerald-500/[0.01]' : 'border-slate-800 hover:border-orange-500/30'}`}>
              <div className="flex items-start justify-between mb-2.5">
                <div className="flex items-center space-x-2">
                  <div className={`w-5 h-5 rounded flex items-center justify-center font-bold text-[10px] ${state.filesLoaded.shopee ? 'bg-emerald-500/20 text-emerald-400' : 'bg-orange-500/10 text-orange-400'}`}>1</div>
                  <h3 className="text-xs font-semibold text-slate-200">File Shopee (Mass Update)</h3>
                </div>
                <span className={`px-2 py-0.5 rounded text-[9px] font-bold uppercase border ${state.filesLoaded.shopee ? 'bg-emerald-500/10 text-emerald-400 border-emerald-500/20' : 'bg-slate-800 text-slate-500 border-slate-700'}`}>
                  {state.filesLoaded.shopee ? 'Đã Nạp' : 'Trống'}
                </span>
              </div>
              
              <label className="relative flex flex-col items-center justify-center border border-dashed border-slate-700 hover:border-orange-500/60 rounded-lg p-3.5 cursor-pointer bg-slate-900/40 hover:bg-slate-900/80 transition-all">
                <FileSpreadsheet className={`h-7 w-7 mb-1.5 transition-colors ${state.filesLoaded.shopee ? 'text-emerald-400' : 'text-slate-500 group-hover:text-orange-400'}`} />
                <span className="text-xs text-slate-300 text-center font-medium truncate max-w-xs px-2">
                  {state.shopeeFileName || 'Chọn file Shopee Stock Update...'}
                </span>
                {shopeeFileSize && <span className="text-[10px] text-slate-500 mt-1">{shopeeFileSize}</span>}
                <input 
                  type="file" 
                  ref={shopeeInputRef}
                  accept=".xlsx, .xls" 
                  className="hidden" 
                  onChange={handleShopeeUpload}
                />
              </label>
            </div>

            {/* Step 2: Warehouse Stock Files */}
            <div className={`bg-slate-850 border rounded-xl p-4 transition-all duration-300 ${state.filesLoaded.inventory ? 'border-emerald-500/30 bg-emerald-500/[0.01]' : 'border-slate-800 hover:border-blue-500/30'}`}>
              <div className="flex items-start justify-between mb-2.5">
                <div className="flex items-center space-x-2">
                  <div className={`w-5 h-5 rounded flex items-center justify-center font-bold text-[10px] ${state.filesLoaded.inventory ? 'bg-emerald-500/20 text-emerald-400' : 'bg-blue-500/10 text-blue-400'}`}>2</div>
                  <h3 className="text-xs font-semibold text-slate-200">File Tồn Kho Tổng (HN, HCM)</h3>
                </div>
                <span className={`px-2 py-0.5 rounded text-[9px] font-bold uppercase border ${state.filesLoaded.inventory ? 'bg-blue-500/10 text-blue-400 border-blue-500/20' : 'bg-slate-800 text-slate-500 border-slate-700'}`}>
                  {state.filesLoaded.inventory ? `${inventoryFiles.length} File` : 'Trống'}
                </span>
              </div>
              
              <label className="relative flex flex-col items-center justify-center border border-dashed border-slate-700 hover:border-blue-500/60 rounded-lg p-3.5 cursor-pointer bg-slate-900/40 hover:bg-slate-900/80 transition-all group">
                <Layers className={`h-7 w-7 mb-1.5 transition-colors ${state.filesLoaded.inventory ? 'text-blue-400' : 'text-slate-500 group-hover:text-blue-400'}`} />
                <span className="text-xs text-slate-300 text-center font-medium">
                  Tải lên file kho (Hà Nội, Sài Gòn...)
                </span>
                <span className="text-[9px] text-slate-500 mt-1">Hỗ trợ tải lên nhiều file cùng lúc</span>
                <input 
                  type="file" 
                  ref={inventoryInputRef}
                  accept=".xlsx, .xls, .csv" 
                  multiple 
                  className="hidden" 
                  onChange={handleInventoryUpload}
                />
              </label>

              {inventoryFiles.length > 0 && (
                <div className="mt-3 space-y-1.5">
                  <div className="text-[10px] font-bold text-slate-400 uppercase tracking-wider mb-1">Danh sách file tồn:</div>
                  {inventoryFiles.map((file, idx) => (
                    <div key={idx} className="flex items-center justify-between p-2 rounded bg-slate-900 border border-slate-800 animate-fadeIn">
                      <div className="flex items-center space-x-1.5 min-w-0 max-w-[65%]" title={file.name}>
                        <FileSpreadsheet className="h-3.5 w-3.5 text-blue-400 shrink-0" />
                        <span className="text-[10px] text-slate-300 truncate font-mono">{file.name}</span>
                      </div>
                      <div className="flex space-x-1">
                        {file.hnCount > 0 && <span className="text-[8px] bg-sky-500/10 text-sky-400 px-1 py-0.5 rounded border border-sky-500/20">HN: {file.hnCount}</span>}
                        {file.hcmCount > 0 && <span className="text-[8px] bg-purple-500/10 text-purple-400 px-1 py-0.5 rounded border border-purple-500/20">SG: {file.hcmCount}</span>}
                      </div>
                    </div>
                  ))}
                </div>
              )}
            </div>

            {/* Step 3: Salework Combo mapping Files */}
            <div className={`bg-slate-850 border rounded-xl p-4 transition-all duration-300 ${state.filesLoaded.combo ? 'border-emerald-500/30 bg-emerald-500/[0.01]' : 'border-slate-800 hover:border-purple-500/30'}`}>
              <div className="flex items-start justify-between mb-2.5">
                <div className="flex items-center space-x-2">
                  <div className={`w-5 h-5 rounded flex items-center justify-center font-bold text-[10px] ${state.filesLoaded.combo ? 'bg-emerald-500/20 text-emerald-400' : 'bg-purple-500/10 text-purple-400'}`}>3</div>
                  <h3 className="text-xs font-semibold text-slate-200">File SP Combo (Salework)</h3>
                </div>
                <span className={`px-2 py-0.5 rounded text-[9px] font-bold uppercase border ${state.filesLoaded.combo ? 'bg-purple-500/10 text-purple-400 border-purple-500/20' : 'bg-slate-800 text-slate-500 border-slate-700'}`}>
                  {state.filesLoaded.combo ? `${comboFiles.length} File` : 'Trống'}
                </span>
              </div>
              
              <label className="relative flex flex-col items-center justify-center border border-dashed border-slate-700 hover:border-purple-500/60 rounded-lg p-3.5 cursor-pointer bg-slate-900/40 hover:bg-slate-900/80 transition-all group">
                <LinkIcon className={`h-7 w-7 mb-1.5 transition-colors ${state.filesLoaded.combo ? 'text-purple-400' : 'text-slate-500 group-hover:text-purple-400'}`} />
                <span className="text-xs text-slate-300 text-center font-medium">
                  Tải lên file danh sách map Combo
                </span>
                <span className="text-[9px] text-slate-500 mt-1">Đọc thông minh tất cả các Sheet trong file</span>
                <input 
                  type="file" 
                  ref={comboInputRef}
                  accept=".xlsx, .xls, .csv" 
                  multiple 
                  className="hidden" 
                  onChange={handleComboUpload}
                />
              </label>

              {comboFiles.length > 0 && (
                <div className="mt-3 space-y-1.5">
                  <div className="text-[10px] font-bold text-slate-400 uppercase tracking-wider mb-1">Danh sách file Combo:</div>
                  {comboFiles.map((file, idx) => (
                    <div key={idx} className="flex items-center justify-between p-2 rounded bg-slate-900 border border-slate-800 animate-fadeIn">
                      <div className="flex items-center space-x-1.5 min-w-0 max-w-[70%]" title={file.name}>
                        <FileSpreadsheet className="h-3.5 w-3.5 text-purple-400 shrink-0" />
                        <span className="text-[10px] text-slate-300 truncate font-mono">{file.name}</span>
                      </div>
                      <span className="text-[8px] bg-purple-500/10 text-purple-400 px-1.5 py-0.5 rounded border border-purple-500/20 shrink-0 font-medium">
                        {file.count} rules
                      </span>
                    </div>
                  ))}
                  <div className="text-[9px] text-slate-400/80 italic p-1 bg-slate-900/60 rounded border border-slate-800/80">
                    💡 <span className="font-semibold text-amber-500">Mới:</span> Nếu cột H trống, hệ thống tự động sinh số thứ tự và gán giá trị 0 khi đối soát!
                  </div>
                </div>
              )}
            </div>

          </div>

          {/* Error & Success Messages */}
          {(errorMessage || successMessage) && (
            <div className="px-4 py-1.5 bg-slate-950/40 border-t border-slate-800 shrink-0 space-y-1.5">
              {errorMessage && (
                <div className="flex items-start text-xs text-rose-400 bg-rose-500/10 border border-rose-500/20 p-2.5 rounded-lg animate-fadeIn text-[11px] leading-relaxed">
                  <AlertCircle className="h-4 w-4 mr-1.5 shrink-0 text-rose-500 self-start" />
                  <span>{errorMessage}</span>
                </div>
              )}
              {successMessage && (
                <div className="flex items-start text-xs text-emerald-400 bg-emerald-500/10 border border-emerald-500/20 p-2.5 rounded-lg animate-fadeIn text-[11px] leading-relaxed">
                  <CheckCircle2 className="h-4 w-4 mr-1.5 shrink-0 text-emerald-500" />
                  <span>{successMessage}</span>
                </div>
              )}
            </div>
          )}

          {/* Result download section */}
          {state.finalBlobUrl && (
            <div className="p-4 border-t border-slate-800 shrink-0 bg-slate-950/60 animate-fadeIn">
              <div className="bg-slate-900 border border-emerald-500/30 rounded-xl p-3 flex flex-col shadow-inner">
                <div className="flex items-center justify-center mb-2">
                  <span className="inline-flex items-center text-[10px] text-emerald-400 bg-emerald-500/10 px-2 py-1 rounded-full border border-emerald-500/20 font-bold tracking-wide uppercase">
                    <Sparkles className="h-3 w-3 mr-1" /> Đồng bộ thành công
                  </span>
                </div>
                <p className="text-[10px] text-slate-300 font-mono mb-3 text-center truncate w-full border border-slate-800 bg-slate-950 p-2 rounded" title={state.finalFileName}>
                  {state.finalFileName}
                </p>
                <button 
                  onClick={handleDownload}
                  className="w-full cursor-pointer bg-gradient-to-r from-emerald-500 to-teal-500 hover:from-emerald-400 hover:to-teal-400 text-slate-950 font-black text-xs py-2.5 rounded-lg flex items-center justify-center space-x-2 shadow-lg shadow-emerald-500/10 transition-transform active:scale-[0.98]"
                >
                  <Download className="h-4 w-4" />
                  <span>TẢI FILE MASS UPDATE VỀ MÁY</span>
                </button>
              </div>
            </div>
          )}

          {/* Big Process Button */}
          <div className="p-4 border-t border-slate-800 shrink-0 bg-slate-950/40">
            <button 
              onClick={handleProcessReconciliation}
              disabled={!state.filesLoaded.shopee || isProcessing}
              className={`w-full py-3 px-4 rounded-xl shadow-lg border flex items-center justify-center space-x-2 transition-all duration-300 font-bold text-xs cursor-pointer ${
                state.filesLoaded.shopee && !isProcessing
                  ? 'bg-gradient-to-r from-orange-500 to-amber-500 hover:from-orange-600 hover:to-amber-600 border-orange-500 hover:scale-[1.01] active:scale-[0.98]'
                  : 'bg-slate-800/50 border-slate-800 text-slate-500 cursor-not-allowed'
              }`}
            >
              {isProcessing ? (
                <>
                  <RefreshCw className="h-4 w-4 animate-spin text-orange-400" />
                  <span>ĐANG LOGIC HÓA DỮ LIỆU...</span>
                </>
              ) : (
                <>
                  <Sparkles className="h-4 w-4" />
                  <span>ĐỒNG BỘ TỒN KHO &amp; COMBO KHÁ GIẦU</span>
                </>
              )}
            </button>
          </div>
        </section>

        {/* Right Dashboard Column */}
        <section className="lg:col-span-8 bg-slate-950 flex flex-col h-full overflow-hidden relative">
          
          {/* Quick Stats Grid */}
          <div className="p-4 grid grid-cols-2 md:grid-cols-4 gap-3 shrink-0 bg-slate-900/40 border-b border-slate-800/60">
            <div className="bg-slate-900/80 border border-slate-800/80 rounded-xl p-3 flex flex-col shadow-sm">
              <span className="text-[10px] text-slate-400 uppercase font-black tracking-wider mb-1 flex items-center">
                <FileSpreadsheet className="h-3 w-3 mr-1 text-slate-500" /> Tổng SP Sàn
              </span>
              <span className="text-xl font-bold font-mono text-slate-100">
                {state.stats.totalRows.toLocaleString()}
              </span>
            </div>
            
            <div className="bg-slate-900/80 border border-slate-800/80 rounded-xl p-3 flex flex-col shadow-sm">
              <span className="text-[10px] text-sky-400 uppercase font-black tracking-wider mb-1 flex items-center">
                <Layers className="h-3 w-3 mr-1" /> Đã khớp Hà Nội
              </span>
              <span className="text-xl font-bold font-mono text-sky-400">
                {state.stats.hnMatched.toLocaleString()}
              </span>
            </div>
            
            <div className="bg-slate-900/80 border border-slate-800/80 rounded-xl p-3 flex flex-col shadow-sm">
              <span className="text-[10px] text-purple-400 uppercase font-black tracking-wider mb-1 flex items-center">
                <Layers className="h-3 w-3 mr-1" /> Đã khớp Sài Gòn
              </span>
              <span className="text-xl font-bold font-mono text-purple-400">
                {state.stats.hcmMatched.toLocaleString()}
              </span>
            </div>
            
            <div className={`border rounded-xl p-3 flex flex-col shadow-sm transition-colors ${state.stats.unmatched > 0 ? 'bg-rose-500/[0.02] border-rose-500/20' : 'bg-slate-900/80 border-slate-800/80'}`}>
              <span className="text-[10px] text-amber-500 uppercase font-black tracking-wider mb-1 flex items-center">
                <AlertCircle className="h-3 w-3 mr-1 text-amber-500 animate-pulse" /> Lỗi SKU / Thiếu Tồn
              </span>
              <span className={`text-xl font-bold font-mono ${state.stats.unmatched > 0 ? 'text-rose-400 animate-pulse' : 'text-slate-400'}`}>
                {state.stats.unmatched.toLocaleString()}
              </span>
            </div>
          </div>

          {/* Filters and Controls */}
          <div className="p-4 bg-slate-950 shrink-0 border-b border-slate-800/60 flex flex-col md:flex-row md:items-center justify-between gap-3">
            
            {/* Search inputs */}
            <div className="flex flex-1 items-center max-w-md relative">
              <Search className="h-4 w-4 text-slate-500 absolute left-3 pointer-events-none" />
              <input
                type="text"
                placeholder="Tìm kiếm dòng sản phẩm, SKU hoặc Mã Phân Loại..."
                value={searchQuery}
                onChange={e => setSearchQuery(e.target.value)}
                className="w-full bg-slate-900 border border-slate-800 rounded-lg pl-9 pr-3 py-1.5 text-xs text-slate-100 placeholder-slate-500 focus:outline-none focus:border-orange-500 transition-colors"
              />
            </div>

            {/* Product combo filters */}
            <div className="flex items-center space-x-2">
              <span className="text-[10px] font-bold text-slate-500 uppercase tracking-wide">Bộ lọc:</span>
              <select
                value={filterProductType}
                onChange={e => setFilterProductType(e.target.value as any)}
                className="bg-slate-900 border border-slate-800 rounded-lg py-1.5 px-3 text-xs text-slate-200 focus:outline-none focus:border-orange-500 transition-colors font-medium"
              >
                <option value="all">Tất cả sản phẩm</option>
                <option value="retail">Chỉ sản phẩm Lẻ</option>
                <option value="combo">Chỉ sản phẩm Combo</option>
              </select>
            </div>
          </div>

          {/* Audit tabs */}
          <div className="p-4 pt-3 pb-0 flex flex-col sm:flex-row sm:items-center sm:justify-between bg-slate-950 shrink-0 border-b border-slate-800/40 gap-3">
            <div className="flex space-x-1.5 bg-slate-900/80 border border-slate-800/80 p-1 rounded-xl">
              <button
                onClick={() => setActiveTab('success')}
                className={`px-3 py-1.5 rounded-lg text-xs font-bold transition-all duration-200 flex items-center space-x-2 cursor-pointer ${
                  activeTab === 'success' 
                    ? 'bg-slate-800 text-emerald-400 shadow-sm' 
                    : 'text-slate-400 hover:text-slate-200 hover:bg-slate-800/40'
                }`}
              >
                <CheckCircle2 className="h-3.5 w-3.5" />
                <span>Đã Đồng Bộ</span>
                <span className="bg-slate-950 text-slate-300 px-2 py-0.5 rounded-full text-[10px] font-mono font-medium">
                  {state.successRows.length}
                </span>
              </button>

              <button
                onClick={() => setActiveTab('ignored')}
                className={`px-3 py-1.5 rounded-lg text-xs font-bold transition-all duration-200 flex items-center space-x-2 cursor-pointer ${
                  activeTab === 'ignored' 
                    ? 'bg-slate-800 text-amber-400 shadow-sm' 
                    : 'text-slate-400 hover:text-slate-200 hover:bg-slate-800/40'
                }`}
              >
                <Info className="h-3.5 w-3.5" />
                <span>Bỏ Qua (Giữ Nguyên)</span>
                <span className="bg-slate-950 text-slate-300 px-2 py-0.5 rounded-full text-[10px] font-mono font-medium">
                  {state.ignoredRows.length}
                </span>
              </button>

              <button
                onClick={() => setActiveTab('notFound')}
                className={`px-3 py-1.5 rounded-lg text-xs font-bold transition-all duration-200 flex items-center space-x-2 cursor-pointer ${
                  activeTab === 'notFound' 
                    ? 'bg-slate-800 text-rose-400 shadow-sm' 
                    : 'text-slate-400 hover:text-slate-200 hover:bg-slate-800/40'
                }`}
              >
                <XCircle className="h-3.5 w-3.5 text-rose-400" />
                <span>Lỗi / Thiếu Tồn</span>
                <span className={`px-2 py-0.5 rounded-full text-[10px] font-mono font-medium ${state.notFoundRows.length > 0 ? 'bg-rose-500/20 text-rose-400' : 'bg-slate-950 text-slate-400'}`}>
                  {state.notFoundRows.length}
                </span>
              </button>
            </div>

            {/* Contextual Export buttons relative to selected tabs */}
            {(state.successRows.length > 0 || state.ignoredRows.length > 0 || state.notFoundRows.length > 0) && (
              <div className="pb-3 sm:pb-0">
                {activeTab === 'success' && state.successRows.length > 0 && (
                  <button
                    onClick={handleDownloadSuccessExcel}
                    className="flex items-center space-x-1.5 px-3 py-1.5 rounded-lg border border-emerald-500/20 bg-emerald-500/10 hover:bg-emerald-500/20 text-emerald-400 text-xs font-bold cursor-pointer transition-all active:scale-[0.98] shadow-sm shadow-emerald-500/5 hover:scale-[1.01]"
                  >
                    <Download className="h-3.5 w-3.5" />
                    <span>Tải Danh Sách Đã Đồng Bộ (XLSX)</span>
                  </button>
                )}
                {activeTab === 'ignored' && state.ignoredRows.length > 0 && (
                  <button
                    onClick={handleDownloadIgnoredExcel}
                    className="flex items-center space-x-1.5 px-3 py-1.5 rounded-lg border border-amber-500/20 bg-amber-500/10 hover:bg-amber-500/20 text-amber-400 text-xs font-bold cursor-pointer transition-all active:scale-[0.98] shadow-sm shadow-amber-500/5 hover:scale-[1.01]"
                  >
                    <Download className="h-3.5 w-3.5" />
                    <span>Tải Danh Sách Bỏ Qua (XLSX)</span>
                  </button>
                )}
                {activeTab === 'notFound' && state.notFoundRows.length > 0 && (
                  <button
                    onClick={handleDownloadNotFoundExcel}
                    className="flex items-center space-x-1.5 px-3 py-1.5 rounded-lg border border-rose-500/20 bg-rose-500/10 hover:bg-rose-500/20 text-rose-400 text-xs font-bold cursor-pointer transition-all active:scale-[0.98] shadow-sm shadow-rose-500/5 hover:scale-[1.01]"
                  >
                    <Download className="h-3.5 w-3.5" />
                    <span>Tải Danh Sách Lỗi/Thiếu Tồn (XLSX)</span>
                  </button>
                )}
              </div>
            )}
          </div>

          {/* Main Table Segment */}
          <div className="flex-1 p-4 overflow-hidden relative min-h-0 bg-slate-950">
            <div className="absolute inset-0 m-4 border border-slate-800 bg-slate-900 rounded-xl overflow-hidden flex flex-col shadow-inner">
              
              <div className="flex-1 overflow-auto dark-scrollbar">
                
                {/* 1. Tab SUCCESS */}
                {activeTab === 'success' && (
                  <table className="w-full text-left border-collapse text-xs">
                    <thead className="bg-slate-850/90 sticky top-0 z-10 shadow-sm border-b border-slate-800">
                      <tr>
                        <th className="p-3 text-slate-400 font-bold uppercase tracking-wider w-[40%] text-[10px]">Tên Sản Phẩm (Đã Khớp)</th>
                        <th className="p-3 text-slate-400 font-bold uppercase tracking-wider text-center text-[10px]">Phân loại</th>
                        <th className="p-3 text-slate-400 font-bold uppercase tracking-wider text-center text-[10px]">Mã SKU / Liên Kết</th>
                        <th className="p-3 text-slate-400 font-bold uppercase tracking-wider text-center text-[10px]">Tồn HN (Cũ ➔ Mới)</th>
                        <th className="p-3 text-slate-400 font-bold uppercase tracking-wider text-center text-[10px]">Tồn SG (Cũ ➔ Mới)</th>
                      </tr>
                    </thead>
                    <tbody className="divide-y divide-slate-800/50 text-slate-300">
                      {filteredSuccess.length === 0 ? (
                        <tr>
                          <td colSpan={5} className="p-12 text-center text-slate-500 font-medium">
                            <Info className="h-8 w-8 mx-auto mb-2 text-slate-600" />
                            {state.successRows.length === 0 
                              ? 'Chưa có sản phẩm nào được map thành công. Tải file và ấn nút "Đồng bộ".'
                              : 'Không tìm thấy sản phẩm trùng khớp với bộ lọc/từ khóa.'
                            }
                          </td>
                        </tr>
                      ) : (
                        filteredSuccess.map((row, idx) => {
                          const rowId = `success-${idx}`;
                          const isExpanded = !!expandedRows[rowId];
                          return (
                            <React.Fragment key={idx}>
                              <tr 
                                onClick={() => row.typeLabel === 'Combo' && toggleRowExpanded(rowId)}
                                className={`transition-colors border-b border-slate-805 ${row.typeLabel === 'Combo' ? 'hover:bg-purple-500/[0.02] cursor-pointer' : 'hover:bg-slate-800/40'}`}
                              >
                                <td className="p-3 font-medium min-w-0">
                                  <div className="flex items-start">
                                    {row.typeLabel === 'Combo' && (
                                      <span className="mt-0.5 mr-1.5 text-slate-500">
                                        {isExpanded ? <ChevronDown className="h-4 w-4" /> : <ChevronRight className="h-4 w-4" />}
                                      </span>
                                    )}
                                    <div className="truncate max-w-[280px]" title={row.name}>
                                      {row.name}
                                    </div>
                                  </div>
                                </td>
                                <td className="p-3 text-center">
                                  <span className={`inline-flex px-2 py-0.5 rounded text-[10px] font-bold uppercase tracking-wider border ${
                                    row.typeLabel === 'Combo' 
                                      ? 'bg-purple-500/10 text-purple-400 border-purple-500/20' 
                                      : 'bg-blue-500/10 text-blue-400 border-blue-500/20'
                                  }`}>
                                    {row.typeLabel}
                                  </span>
                                </td>
                                <td className="p-3 text-center">
                                  <span className="font-mono text-xs text-slate-300 bg-slate-950 px-2 py-1 rounded max-w-[170px] truncate inline-block border border-slate-800" title={row.sku}>
                                    {row.sku}
                                  </span>
                                </td>
                                <td className="p-3 text-center font-mono font-semibold">
                                  <div className="flex items-center justify-center space-x-1.5">
                                    <span className="text-slate-500 line-through text-[11px]">{row.oldHn}</span>
                                    <span className="text-slate-600 text-[10px]">➔</span>
                                    <span className="text-emerald-400 font-bold">{row.newHn}</span>
                                  </div>
                                </td>
                                <td className="p-3 text-center font-mono font-semibold">
                                  <div className="flex items-center justify-center space-x-1.5">
                                    <span className="text-slate-500 line-through text-[11px]">{row.oldHcm}</span>
                                    <span className="text-slate-600 text-[10px]">➔</span>
                                    <span className="text-emerald-400 font-bold">{row.newHcm}</span>
                                  </div>
                                </td>
                              </tr>
                              {isExpanded && row.componentsDetails && (
                                <tr className="bg-slate-950/60 transition-all">
                                  <td colSpan={5} className="p-3 text-left border-l-2 border-purple-500">
                                    <div className="space-y-1 bg-slate-900 border border-slate-800/60 p-2.5 rounded-lg text-slate-300">
                                      <div className="text-[10px] font-bold text-slate-400 flex items-center uppercase tracking-wider">
                                        <Info className="h-3 w-3 mr-1 text-purple-400" /> Cách tính tồn Combo từ các mã con:
                                      </div>
                                      <p className="font-mono text-[11px] text-purple-300 select-all leading-relaxed bg-slate-950 p-2 rounded">
                                        {row.componentsDetails}
                                      </p>
                                      <p className="text-[10px] text-slate-500 italic mt-0.5">
                                        * Tổng tồn combo bằng tồn thấp nhất của các thành phần con chia số lượng combo tương ứng.
                                      </p>
                                    </div>
                                  </td>
                                </tr>
                              )}
                            </React.Fragment>
                          );
                        })
                      )}
                    </tbody>
                  </table>
                )}

                {/* 2. Tab IGNORED */}
                {activeTab === 'ignored' && (
                  <table className="w-full text-left border-collapse text-xs">
                    <thead className="bg-slate-850/90 sticky top-0 z-10 shadow-sm border-b border-slate-800">
                      <tr>
                        <th className="p-3 text-slate-400 font-bold uppercase tracking-wider w-[55%] text-[10px]">Tên Sản Phẩm (Bỏ Qua - Ko tìm thấy Combo trong File SW)</th>
                        <th className="p-3 text-slate-400 font-bold uppercase tracking-wider text-center text-[10px]">Tồn HN (Giữ Nguyên)</th>
                        <th className="p-3 text-slate-400 font-bold uppercase tracking-wider text-center text-[10px]">Tồn SG (Giữ Nguyên)</th>
                        <th className="p-3 text-slate-400 font-bold uppercase tracking-wider w-[25%] text-[10px]">Lý do</th>
                      </tr>
                    </thead>
                    <tbody className="divide-y divide-slate-800/50 text-slate-300">
                      {filteredIgnored.length === 0 ? (
                        <tr>
                          <td colSpan={4} className="p-12 text-center text-slate-500 font-medium">
                            <Info className="h-8 w-8 mx-auto mb-2 text-slate-600" />
                            {state.ignoredRows.length === 0 
                              ? 'Chưa có sản phẩm nào được đưa vào hàng đợi bỏ qua.'
                              : 'Không tìm thấy sản phẩm trùng khớp với từ khóa tìm kiếm.'
                            }
                          </td>
                        </tr>
                      ) : (
                        filteredIgnored.map((row, idx) => (
                          <tr key={idx} className="hover:bg-slate-800/40 transition-colors border-b border-slate-805">
                            <td className="p-3 font-medium truncate max-w-[280px]" title={row.name}>{row.name}</td>
                            <td className="p-3 text-center font-mono font-medium">
                              <span className="bg-slate-950 px-2 py-1 rounded border border-slate-800 text-slate-400">{row.oldHn}</span>
                            </td>
                            <td className="p-3 text-center font-mono font-medium">
                              <span className="bg-slate-950 px-2 py-1 rounded border border-slate-800 text-slate-400">{row.oldHcm}</span>
                            </td>
                            <td className="p-3 text-slate-400 text-[11px] leading-relaxed italic">{row.reason || "Chưa có quy tắc combo"}</td>
                          </tr>
                        ))
                      )}
                    </tbody>
                  </table>
                )}

                {/* 3. Tab NOT FOUND */}
                {activeTab === 'notFound' && (
                  <table className="w-full text-left border-collapse text-xs">
                    <thead className="bg-slate-850/90 sticky top-0 z-10 shadow-sm border-b border-slate-800">
                      <tr>
                        <th className="p-3 text-slate-400 font-bold uppercase tracking-wider w-[35%] text-[10px]">Tên Sản Phẩm</th>
                        <th className="p-3 text-slate-400 font-bold uppercase tracking-wider text-center text-[10px]">Phân loại</th>
                        <th className="p-3 text-slate-400 font-bold uppercase tracking-wider text-center text-[10px]">Mã SKU / Mã lỗi</th>
                        <th className="p-3 text-slate-400 font-bold uppercase tracking-wider text-center text-[10px]">Tồn HN (Giữ nguyên)</th>
                        <th className="p-3 text-slate-400 font-bold uppercase tracking-wider text-center text-[10px]">Tồn SG (Giữ nguyên)</th>
                        <th className="p-3 text-slate-400 font-bold uppercase tracking-wider w-[25%] text-[10px]">Cảnh báo Lỗi</th>
                      </tr>
                    </thead>
                    <tbody className="divide-y divide-slate-800/50 text-slate-300">
                      {filteredNotFound.length === 0 ? (
                        <tr>
                          <td colSpan={6} className="p-12 text-center text-slate-500 font-medium">
                            <CheckCircle2 className="h-8 w-8 mx-auto mb-2 text-emerald-500" />
                            Quá tuyệt vời! Không có lỗi hoặc sản phẩm thiếu liên kết trong đợt này.
                          </td>
                        </tr>
                      ) : (
                        filteredNotFound.map((row, idx) => (
                          <tr key={idx} className="hover:bg-slate-800/40 transition-colors border-b border-rose-900/10">
                            <td className="p-3 font-medium truncate max-w-[200px]" title={row.name}>{row.name}</td>
                            <td className="p-3 text-center">
                              <span className={`px-2 py-0.5 rounded text-[10px] font-bold uppercase ${
                                row.typeLabel === 'Combo' 
                                  ? 'bg-purple-500/10 text-purple-400 border border-purple-500/20' 
                                  : 'bg-blue-500/10 text-blue-400 border border-blue-500/20'
                              }`}>
                                {row.typeLabel}
                              </span>
                            </td>
                            <td className="p-3 text-center">
                              <span className="font-mono text-xs text-rose-300 bg-rose-500/5 px-2 py-1 rounded inline-block max-w-[150px] truncate border border-rose-500/20" title={row.sku}>
                                {row.sku}
                              </span>
                            </td>
                            <td className="p-3 text-center font-mono">
                              <span className="bg-slate-950 px-2 py-1 rounded border border-slate-800 text-slate-400">{row.oldHn}</span>
                            </td>
                            <td className="p-3 text-center font-mono">
                              <span className="bg-slate-950 px-2 py-1 rounded border border-slate-800 text-slate-400">{row.oldHcm}</span>
                            </td>
                            <td className="p-3 text-rose-400 text-[11px] leading-relaxed">
                              <div className="flex items-center">
                                <AlertTriangle className="h-3.5 w-3.5 mr-1 text-amber-500 shrink-0" />
                                <span className="line-clamp-2 select-all font-medium">{row.warning}</span>
                              </div>
                            </td>
                          </tr>
                        ))
                      )}
                    </tbody>
                  </table>
                )}

              </div>
              
              {/* Counter status label */}
              <div className="p-3 bg-slate-950/80 border-t border-slate-800 flex flex-col sm:flex-row sm:items-center sm:justify-between gap-2.5 text-[10px] text-slate-500">
                <div className="flex items-center space-x-2">
                  <span className="w-1.5 h-1.5 rounded-full bg-orange-400 animate-pulse"></span>
                  <span>Đang xem {activeTab === 'success' ? filteredSuccess.length : activeTab === 'ignored' ? filteredIgnored.length : filteredNotFound.length} trên tổng số dòng kết quả.</span>
                </div>
                <div>
                  <span>Hệ thống áp dụng logic <b>H trống ➔ Combo theo thứ tự (giá trị 0)</b> cực kỳ chặt chẽ.</span>
                </div>
              </div>

            </div>
          </div>

        </section>

      </main>

    </div>
  );
}
