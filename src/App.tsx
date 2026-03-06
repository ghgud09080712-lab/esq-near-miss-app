import React, { useState, useRef, useCallback, useEffect } from 'react';
import { analyzeSafetyAll, generateSafetyImage } from './services/aiService';
import { OHYOUNG_LOGO } from './components/PosterComponents';
import * as XLSX from 'xlsx-js-style';
import { 
  BarChart, 
  Bar, 
  XAxis, 
  YAxis, 
  CartesianGrid, 
  Tooltip, 
  ResponsiveContainer, 
  Cell,
  PieChart,
  Pie,
  Legend
} from 'recharts';

const OHYOUNG_ICON = "data:image/svg+xml;charset=utf-8,%3Csvg xmlns='http://www.w3.org/2000/svg' viewBox='0 0 60 60'%3E%3Cg transform='translate(5, 5)'%3E%3Ccircle cx='25' cy='25' r='23' fill='none' stroke='%231B5299' stroke-width='4.5'/%3E%3Cpath d='M25 28 L25 42 M25 22 L13 13 M25 22 L37 13' stroke='%231B5299' stroke-width='10' stroke-linecap='round' stroke-linejoin='round'/%3E%3Cpath d='M25 28 L25 42 M25 22 L13 13 M25 22 L37 13' stroke='white' stroke-width='3' stroke-linecap='round' stroke-linejoin='round'/%3E%3C/g%3E%3C/svg%3E";
import { Poster } from './components/Poster';
import { renderPosterCanvas } from './utils/canvasUtils';
import { 
  LayoutDashboard, 
  Settings, 
  Bell, 
  Search, 
  Plus, 
  Upload, 
  FileText, 
  Trash2, 
  ChevronRight, 
  ChevronLeft, 
  Download, 
  FileSpreadsheet, 
  AlertCircle, 
  AlertTriangle,
  CheckCircle2, 
  Loader2,
  ExternalLink,
  ShieldCheck,
  History,
  Info,
  TrendingUp,
  TrendingDown,
  Activity,
  Zap,
  Folder,
  FolderOpen,
  ChevronDown,
  Calendar as CalendarIcon,
  Users
} from 'lucide-react';
import { motion, AnimatePresence } from 'motion/react';

export default function App() {
  const [activeTab, setActiveTab] = useState<'dashboard' | 'workspace' | 'history' | 'excel'>('dashboard');
  const [items, setItems] = useState<any[]>([]);
  const [history, setHistory] = useState<any[]>([]);
  const [drag, setDrag] = useState(false);
  const [proc, setProc] = useState(false);
  const [pdfLoading, setPdfLoading] = useState(false);
  const [previewIdx, setPreviewIdx] = useState<number | null>(null);
  const [err, setErr] = useState<string | null>(null);
  const [hasKey, setHasKey] = useState<boolean | null>(true);
  const [sidebarOpen, setSidebarOpen] = useState(true);
  const [expandedFolders, setExpandedFolders] = useState<string[]>([]);
  const [selectedItems, setSelectedItems] = useState<string[]>([]);
  const [excelSearch, setExcelSearch] = useState('');
  const [excelDeptFilter, setExcelDeptFilter] = useState('All');
  const fRef = useRef<HTMLInputElement>(null);

  const groupedHistory = React.useMemo(() => {
    const groups: { [key: string]: any[] } = {};
    history.forEach(item => {
      // 발생일자 우선, 없으면 업로드 시간
      const dateStr = item.excelData?.date || item.data?.date || item.timestamp;
      let date = new Date(dateStr);
      if (isNaN(date.getTime())) {
        date = new Date(item.timestamp);
      }
      
      const year = date.getFullYear();
      const month = date.getMonth() + 1;
      const key = `${year}년 ${month}월`;
      if (!groups[key]) groups[key] = [];
      groups[key].push(item);
    });
    
    return Object.keys(groups)
      .sort((a, b) => {
        const [yA, mA] = a.replace('년 ', '-').replace('월', '').split('-').map(Number);
        const [yB, mB] = b.replace('년 ', '-').replace('월', '').split('-').map(Number);
        if (yA !== yB) return yB - yA;
        return mB - mA;
      })
      .map(key => ({
        month: key,
        items: groups[key].sort((a, b) => {
          const dateA = new Date(a.excelData?.date || a.data?.date || a.timestamp);
          const dateB = new Date(b.excelData?.date || b.data?.date || b.timestamp);
          return dateB.getTime() - dateA.getTime();
        })
      }));
  }, [history]);

  const toggleFolder = (month: string) => {
    setExpandedFolders(prev => 
      prev.includes(month) ? prev.filter(m => m !== month) : [...prev, month]
    );
  };

  useEffect(() => {
    const script = document.createElement("script");
    script.src = "https://cdnjs.cloudflare.com/ajax/libs/jspdf/2.5.1/jspdf.umd.min.js";
    script.async = true;
    document.body.appendChild(script);

    const checkKey = async () => {
      if ((window as any).aistudio) {
        try {
          const selected = await (window as any).aistudio.hasSelectedApiKey();
          setHasKey(selected);
        } catch (e) {
          setHasKey(true);
        }
      } else {
        setHasKey(true);
      }
    };
    checkKey();

    // Load history from localStorage
    const savedHistory = localStorage.getItem('ohyoung_history');
    if (savedHistory) {
      try {
        setHistory(JSON.parse(savedHistory));
      } catch (e) {
        console.error("Failed to load history", e);
      }
    }
  }, []);

  useEffect(() => {
    try {
      localStorage.setItem('ohyoung_history', JSON.stringify(history));
    } catch (e) {
      console.error("Failed to save history", e);
      // If quota exceeded, try to save with fewer items
      if (e instanceof DOMException && (e.name === 'QuotaExceededError' || e.name === 'NS_ERROR_DOM_QUOTA_REACHED')) {
        if (history.length > 5) {
          setHistory(prev => prev.slice(0, prev.length - 5));
        }
      }
    }
  }, [history]);

  // Handle side effects when items are updated to 'done'
  useEffect(() => {
    const newlyDone = items.filter(it => it.status === 'done' && !it.archived);
    if (newlyDone.length > 0) {
      // Add to history
      setHistory(h => {
        const newHistory = [...h];
        newlyDone.forEach(item => {
          // Check if already in history to avoid duplicates
          if (!newHistory.some(hist => hist.originalId === item.id)) {
            // Remove images to save space as requested by user
            const { beforeImg, afterImg, file, ...rest } = item;
            newHistory.unshift({
              ...rest,
              beforeImg: null,
              afterImg: null,
              originalId: item.id,
              id: `hist_${Date.now()}_${Math.random().toString(36).substr(2, 5)}`,
              timestamp: new Date().toISOString(),
              file: null
            });
          }
        });
        // Increase limit since we're not storing images (e.g., 500 items)
        return newHistory.slice(0, 500);
      });

      // Mark as archived in items to avoid re-processing
      setItems(prev => prev.map(it => 
        newlyDone.some(nd => nd.id === it.id) ? { ...it, archived: true } : it
      ));

      // Auto-preview first done item if none selected
      if (previewIdx === null) {
        const firstDoneIdx = items.findIndex(it => it.status === 'done');
        if (firstDoneIdx !== -1) setPreviewIdx(firstDoneIdx);
      }
    }
  }, [items, previewIdx]);

  const downloadExcel = () => {
    const done = items.filter(it => it.status === 'done' && it.excelData);
    if (!done.length) return;

    const headers = [
      'No', '발생년도', '발생일', '부서', '작성자', '발굴자', '발생장소', '사고유형', '재해내용', '발생건수', '개선예정일', '개선완료일'
    ];

    const data = done.map((it, idx) => {
      let dept = it.excelData.department || '';
      if (dept.includes('생산 1부') || dept.includes('생산1부')) dept = '생산 1부';
      else if (dept.includes('생산 2부') || dept.includes('생산2부')) dept = '생산 2부';

      return [
        idx + 248, // Start from 248 as requested
        it.excelData.year,
        it.excelData.date,
        dept,
        it.excelData.author,
        it.excelData.discoverer,
        it.excelData.location,
        it.excelData.type,
        it.excelData.description,
        it.excelData.count || 1,
        it.excelData.scheduledDate || it.excelData.date,
        it.excelData.completionDate || it.excelData.date
      ];
    });

    const wsData = [headers, ...data];
    const ws = XLSX.utils.aoa_to_sheet(wsData);

    const borderStyle = {
      top: { style: 'thin' },
      bottom: { style: 'thin' },
      left: { style: 'thin' },
      right: { style: 'thin' }
    };

    const headerStyle = {
      font: { bold: true, color: { rgb: "FFFFFF" } },
      fill: { fgColor: { rgb: "1E40AF" } },
      alignment: { horizontal: "center", vertical: "center" },
      border: borderStyle
    };

    const bodyStyle = {
      alignment: { horizontal: "center", vertical: "center", wrapText: true },
      border: borderStyle
    };

    const range = XLSX.utils.decode_range(ws['!ref'] || 'A1');
    for (let R = range.s.r; R <= range.e.r; ++R) {
      for (let C = range.s.c; C <= range.e.c; ++C) {
        const cellRef = XLSX.utils.encode_cell({ r: R, c: C });
        if (!ws[cellRef]) continue;
        if (R === 0) {
          ws[cellRef].s = headerStyle;
        } else {
          if (C === 8) { // 재해내용 column
            ws[cellRef].s = {
              ...bodyStyle,
              alignment: { horizontal: "left", vertical: "center", wrapText: true }
            };
          } else {
            ws[cellRef].s = bodyStyle;
          }
        }
      }
    }

    ws['!cols'] = [
      { wch: 6 }, { wch: 8 }, { wch: 12 }, { wch: 15 }, { wch: 10 }, { wch: 10 }, 
      { wch: 20 }, { wch: 15 }, { wch: 60 }, { wch: 8 }, { wch: 15 }, { wch: 15 }
    ];
    ws['!rows'] = Array(wsData.length).fill({ hpt: 60 });
    ws['!rows'][0] = { hpt: 35 };

    const wb = XLSX.utils.book_new();
    XLSX.utils.book_append_sheet(wb, ws, "아차사고발생등록대장");
    XLSX.writeFile(wb, "오영_아차사고발생_등록대장.xlsx");
  };

  const handleOpenKey = async () => {
    if ((window as any).aistudio) {
      await (window as any).aistudio.openSelectKey();
      setHasKey(true);
    }
  };

  const addFiles = useCallback((list: FileList) => {
    const ok = ["image/png", "image/jpeg", "image/webp", "application/pdf"];
    const nf = Array.from(list).filter(f => ok.includes(f.type)).slice(0, 10 - items.length);
    if(nf.length) {
      setItems(p => [...p, ...nf.map(file => ({ 
        id: Math.random().toString(36).substr(2, 9), 
        file, 
        displayName: file.name,
        status: "waiting", 
        data: null, 
        error: null, 
        beforeImg: null, 
        afterImg: null, 
        isGeneratingBefore: false, 
        isGeneratingAfter: false 
      }))]);
    }
  }, [items.length]);

  const updateItemById = (id: string, changes: any) => {
    setItems(prev => prev.map(it => it.id === id ? { ...it, ...changes } : it));
  };

  const regenerateImage = async (idx: number, type: string, customPrompt: string) => {
    const target = items[idx];
    if (!target || !target.data) return;
    const isBefore = type === "before";
    updateItemById(target.id, { [isBefore ? "isGeneratingBefore" : "isGeneratingAfter"]: true });
    const updatedData = { ...target.data };
    if (customPrompt !== undefined) {
      if (isBefore) updatedData.beforeImagePrompt = customPrompt;
      else updatedData.afterImagePrompt = customPrompt;
    }
    try {
      const newImg = await generateSafetyImage(customPrompt);
      updateItemById(target.id, { 
        data: updatedData,
        [isBefore ? "beforeImg" : "afterImg"]: newImg,
        [isBefore ? "isGeneratingBefore" : "isGeneratingAfter"]: false
      });
    } catch (e: any) {
      updateItemById(target.id, { [isBefore ? "isGeneratingBefore" : "isGeneratingAfter"]: false });
      setErr(`이미지 재생성 중 오류 발생: ${e.message}`);
    }
  };

  const startAnalysis = async () => {
    const targets = items.filter(it => it.status === "waiting" || it.status === "error");
    if (!targets.length || proc) return;
    setProc(true); setErr(null);
    try {
      setItems(prev => prev.map(it => targets.some(t => t.id === it.id) ? { ...it, status: "analyzing", error: null } : it));
      
      await Promise.all(targets.map(async (target) => {
        try {
          const dataArray = await analyzeSafetyAll(target.file);
          const expandedItems = dataArray.map((unified: any, index: number) => ({
            ...target,
            id: `${target.id}_${index}`,
            data: unified.poster,
            excelData: unified.excel,
            displayName: dataArray.length > 1 ? `${target.file.name} (사례 ${index + 1})` : target.file.name,
            status: "generating_images",
            isGeneratingBefore: true,
            isGeneratingAfter: true
          }));

          setItems(prev => {
            const idx = prev.findIndex(it => it.id === target.id);
            if (idx === -1) return prev; 
            const next = [...prev];
            next.splice(idx, 1, ...expandedItems);
            return next;
          });

          await Promise.all(expandedItems.map(async (expItem) => {
            try {
              const bImg = await generateSafetyImage(expItem.data.beforeImagePrompt);
              updateItemById(expItem.id, { beforeImg: bImg, isGeneratingBefore: false });
              
              // Small delay to avoid rate limits
              await new Promise(r => setTimeout(r, 500));
              
              const aImg = await generateSafetyImage(expItem.data.afterImagePrompt);
              updateItemById(expItem.id, { afterImg: aImg, isGeneratingAfter: false, status: "done" });
            } catch (imgErr) {
              updateItemById(expItem.id, { status: "error", error: "이미지 생성 실패", isGeneratingBefore: false, isGeneratingAfter: false });
            }
          }));
        } catch (e: any) {
          setItems(prev => prev.map(it => it.id === target.id ? { ...it, status: "error", error: e.message } : it));
          setErr(`파일 처리 중 오류 발생: ${e.message}`);
        }
      }));
    } finally {
      setProc(false);
    }
  };

  const downloadAllAsPNG = async () => {
    const done = items.filter(it => it.status === "done" && it.data);
    if (!done.length) return;
    setPdfLoading(true); setErr(null);
    try {
      for (let i = 0; i < done.length; i++) {
        const cv = await renderPosterCanvas(done[i]);
        const blob = await new Promise<Blob | null>(resolve => cv.toBlob(resolve, "image/png"));
        if (blob) {
            const url = URL.createObjectURL(blob);
            const a = document.createElement("a");
            a.download = `아차사고포스터_${done[i].data.title.replace(/[\s\/\\:*?"<>|]/g, '_')}_${i+1}.png`;
            document.body.appendChild(a); a.click(); document.body.removeChild(a); 
            URL.revokeObjectURL(url);
        }
        if (i < done.length - 1) await new Promise(r => setTimeout(r, 1500)); 
      }
    } catch (e) { setErr("PNG 저장 오류"); }
    setPdfLoading(false);
  };

  const downloadAllAsPDF = async () => {
    if (!(window as any).jspdf) { setErr("PDF 엔진 로딩 중..."); return; }
    const done = items.filter(it => it.status === "done" && it.data);
    if (!done.length) return;
    setPdfLoading(true); setErr(null);
    try {
      const { jsPDF } = (window as any).jspdf;
      let pdf: any = null;
      for (let i = 0; i < done.length; i++) {
        const cv = await renderPosterCanvas(done[i]);
        const imgData = cv.toDataURL("image/jpeg", 0.95); 
        const pdfWidth = cv.width / 3; const pdfHeight = cv.height / 3;
        const orientation = pdfWidth > pdfHeight ? "landscape" : "portrait";
        if (i === 0) pdf = new jsPDF({ orientation, unit: "px", format: [pdfWidth, pdfHeight] });
        else pdf.addPage([pdfWidth, pdfHeight], orientation);
        pdf.addImage(imgData, 'JPEG', 0, 0, pdfWidth, pdfHeight);
        if (i < done.length - 1) await new Promise(r => setTimeout(r, 300)); 
      }
      if (pdf) pdf.save(`아차사고포스터_통합본_${done.length}건.pdf`);
    } catch (e: any) { setErr("PDF 저장 오류: " + e.message); }
    setPdfLoading(false);
  };

  const count = (status: string) => items.filter(it => it.status === status).length;
  const doneIndices = items.map((it, idx) => it.status === "done" && it.data ? idx : -1).filter(idx => idx !== -1);
  const currentItem = previewIdx !== null ? items[previewIdx] : null;

  function goToNextPreview() {
    if (previewIdx === null || doneIndices.length === 0) return;
    const currentPos = doneIndices.indexOf(previewIdx);
    if (currentPos < doneIndices.length - 1) setPreviewIdx(doneIndices[currentPos + 1]);
  }

  function goToPrevPreview() {
    if (previewIdx === null || doneIndices.length === 0) return;
    const currentPos = doneIndices.indexOf(previewIdx);
    if (currentPos > 0) setPreviewIdx(doneIndices[currentPos - 1]);
  }

  const currentMonth = new Date().getMonth();
  const currentYear = new Date().getFullYear();
  
  const totalCases = history.length;
  const monthlyCases = history.filter(h => {
    const dateStr = (h.excelData && h.excelData.date) ? h.excelData.date : h.timestamp;
    const d = new Date(dateStr);
    return d.getMonth() === currentMonth && d.getFullYear() === currentYear;
  }).length;

  // Dynamic Chart Data
  const getMonthlyData = () => {
    const months = [];
    const colors = ['#3B82F6', '#10B981', '#F59E0B', '#EF4444', '#8B5CF6', '#EC4899'];
    for (let i = 2; i >= 0; i--) {
      const d = new Date();
      d.setMonth(d.getMonth() - i);
      const m = d.getMonth();
      const y = d.getFullYear();
      const count = history.filter(h => {
        const dateStr = (h.excelData && h.excelData.date) ? h.excelData.date : h.timestamp;
        const hd = new Date(dateStr);
        return hd.getMonth() === m && hd.getFullYear() === y;
      }).length;
      months.push({ 
        month: `${m + 1}월`, 
        count, 
        color: colors[i % colors.length] 
      });
    }
    return months;
  };

  const getDeptData = () => {
    const depts: Record<string, number> = {};
    history.forEach(h => {
      const d = h.excelData?.department || h.data?.department || '미지정';
      depts[d] = (depts[d] || 0) + 1;
    });
    
    const colors = ['#3B82F6', '#10B981', '#F59E0B', '#EF4444', '#8B5CF6', '#EC4899', '#14B8A6', '#F43F5E'];
    const data = Object.entries(depts)
      .sort((a, b) => b[1] - a[1])
      .map(([name, value], i) => ({
        name,
        value,
        color: colors[i % colors.length]
      }));

    return data.length > 0 ? data : [{ name: '데이터 없음', value: 1, color: '#F1F5F9' }];
  };

  const dynamicDashboardData = getMonthlyData();
  const dynamicDeptData = getDeptData();

  const highRiskCount = history.filter(h => h.data?.riskLevel === '상').length;
  const highRiskRatio = history.length > 0 ? ((highRiskCount / history.length) * 100).toFixed(1) : "0";
  const getRiskTypeData = () => {
    const categories = [
      '깔림', '끼임', '넘어짐', '감전', '떨어짐', '맞음', '베임', '찔림', '부딪힘', 
      '물체영 및 무리한 동작', '이상온도접촉', '화학물질 누출', '화학물질 접촉', '화재 폭발'
    ];
    
    const types: Record<string, number> = {};
    categories.forEach(cat => { types[cat] = 0; });
    
    history.forEach(h => {
      if (h.excelData && h.excelData.type) {
        const t = h.excelData.type;
        if (types[t] !== undefined) {
          types[t]++;
        } else {
          // If AI returns something slightly different, try to find a match or add it
          const match = categories.find(c => t.includes(c) || c.includes(t));
          if (match) {
            types[match]++;
          } else {
            types[t] = (types[t] || 0) + 1;
          }
        }
      }
    });
    
    const colors = ['#EF4444', '#F59E0B', '#3B82F6', '#10B981', '#94A3B8', '#6366F1', '#EC4899', '#8B5CF6', '#F43F5E', '#14B8A6'];
    const data = Object.entries(types)
      .filter(([_, value]) => value > 0)
      .map(([name, value], i) => ({
        name,
        value,
        color: colors[i % colors.length]
      }))
      .sort((a, b) => b.value - a.value);
    
    if (data.length === 0) {
      return [{ name: '데이터 없음', value: 1, color: '#F1F5F9' }];
    }
    return data;
  };

  const dynamicRiskTypeData = getRiskTypeData();

  if (hasKey === false) {
    return (
      <div className="min-h-screen bg-slate-950 text-white flex items-center justify-center p-4">
        <motion.div initial={{ opacity: 0, scale: 0.9 }} animate={{ opacity: 1, scale: 1 }} className="max-w-md w-full bg-slate-900 p-10 rounded-[2.5rem] border border-white/10 shadow-2xl text-center">
          <div className="w-20 h-20 bg-red-500/20 rounded-3xl flex items-center justify-center mx-auto mb-8">
            <ShieldCheck className="w-10 h-10 text-red-500" />
          </div>
          <h2 className="text-3xl font-black mb-4 tracking-tight">API 키 인증 필요</h2>
          <p className="text-slate-400 mb-10 text-sm leading-relaxed">
            고품질 AI 이미지 및 분석 기능을 사용하기 위해<br/>
            Google Cloud 유료 프로젝트의 API 키가 필요합니다.
          </p>
          <button onClick={handleOpenKey} className="w-full bg-red-600 hover:bg-red-500 py-5 rounded-2xl font-black text-base shadow-xl shadow-red-600/20 transition-all active:scale-95">
            API 키 선택하기
          </button>
          <a href="https://ai.google.dev/gemini-api/docs/billing" target="_blank" rel="noreferrer" className="inline-flex items-center gap-2 mt-8 text-xs text-slate-500 hover:text-slate-300 underline underline-offset-4">
            결제 관련 가이드 확인 <ExternalLink className="w-3 h-3" />
          </a>
        </motion.div>
      </div>
    );
  }

  return (
    <div className="flex h-screen bg-[#F8FAFC] text-slate-900 overflow-hidden font-sans">
      <style>{`
        .custom-scrollbar::-webkit-scrollbar { width: 5px; height: 5px; }
        .custom-scrollbar::-webkit-scrollbar-track { background: transparent; }
        .custom-scrollbar::-webkit-scrollbar-thumb { background: #E2E8F0; border-radius: 10px; }
        .custom-scrollbar::-webkit-scrollbar-thumb:hover { background: #CBD5E1; }
        .poster-wrapper { width: 794px; min-width: 794px; zoom: 0.9; box-shadow: 0 30px 60px -12px rgba(0,0,0,0.15); border-radius: 8px; overflow: hidden; }
        @media (max-width: 1440px) { .poster-wrapper { zoom: 0.75; } }
        @media (max-width: 1200px) { .poster-wrapper { zoom: 0.6; } }
        @media (max-width: 768px) { .poster-wrapper { zoom: 0.45; } }
      `}</style>

      {/* Sidebar */}
      <motion.aside 
        initial={false}
        animate={{ width: sidebarOpen ? 280 : 80 }}
        className="bg-slate-950 text-white flex flex-col relative z-50 shadow-2xl transition-all duration-300 ease-in-out"
      >
        <div className="p-6 flex flex-col gap-8">
          <div className="flex items-center gap-4 overflow-hidden">
            <div className="w-12 h-12 shrink-0 bg-white rounded-2xl flex items-center justify-center shadow-lg shadow-white/10 overflow-hidden p-2">
              <img src={OHYOUNG_ICON} alt="OHYOUNG Icon" className="w-full h-full object-contain" referrerPolicy="no-referrer" />
            </div>
            {sidebarOpen && (
              <motion.div initial={{ opacity: 0 }} animate={{ opacity: 1 }} className="flex flex-col">
                <span className="text-xl font-black tracking-tighter leading-none">OHYOUNG</span>
                <span className="text-[10px] font-bold text-blue-400 tracking-widest mt-1">ESQ DIVISION</span>
              </motion.div>
            )}
          </div>

          <nav className="flex flex-col gap-2">
            <SidebarItem 
              icon={<LayoutDashboard className="w-5 h-5" />} 
              label="Dashboard" 
              active={activeTab === 'dashboard'} 
              open={sidebarOpen} 
              onClick={() => setActiveTab('dashboard')}
            />
            <SidebarItem 
              icon={<Zap className="w-5 h-5" />} 
              label="Workspace" 
              active={activeTab === 'workspace'} 
              open={sidebarOpen} 
              onClick={() => setActiveTab('workspace')}
            />
            <SidebarItem 
              icon={<History className="w-5 h-5" />} 
              label="History" 
              active={activeTab === 'history'}
              open={sidebarOpen} 
              onClick={() => setActiveTab('history')}
            />
            <SidebarItem 
              icon={<FileSpreadsheet className="w-5 h-5" />} 
              label="EXCEL" 
              active={activeTab === 'excel'}
              open={sidebarOpen} 
              onClick={() => setActiveTab('excel')}
            />
          </nav>
        </div>

        <div className="mt-auto p-6">
          <div className={`bg-slate-900/50 rounded-2xl p-4 border border-white/5 ${sidebarOpen ? '' : 'flex justify-center'}`}>
            {sidebarOpen ? (
              <>
                <div className="text-[10px] font-bold text-slate-500 uppercase tracking-widest mb-2">System Status</div>
                <div className="flex items-center gap-2">
                  <div className="w-2 h-2 rounded-full bg-green-500 animate-pulse"></div>
                  <span className="text-xs font-bold text-slate-300">AI Engine Online</span>
                </div>
              </>
            ) : (
              <div className="w-2 h-2 rounded-full bg-green-500 animate-pulse"></div>
            )}
          </div>
        </div>

        <button 
          onClick={() => setSidebarOpen(!sidebarOpen)}
          className="absolute -right-3 top-20 bg-white text-slate-950 w-6 h-6 rounded-full flex items-center justify-center shadow-xl border border-slate-200 hover:scale-110 transition-transform"
        >
          {sidebarOpen ? <ChevronLeft className="w-4 h-4" /> : <ChevronRight className="w-4 h-4" />}
        </button>
      </motion.aside>

      {/* Main Content */}
      <main className="flex-1 flex flex-col overflow-hidden">
        {/* Top Bar */}
        <header className="h-20 bg-white border-b border-slate-200 px-8 flex items-center justify-between shrink-0">
          <div className="flex flex-col">
            <h2 className="text-xl font-black tracking-tight text-slate-900">
              {activeTab === 'dashboard' ? 'Safety Intelligence' : activeTab === 'workspace' ? 'Safety AI Workspace' : activeTab === 'history' ? 'Processing History' : 'Excel Management'}
            </h2>
            <p className="text-xs text-slate-400 font-medium">
              {activeTab === 'dashboard' ? '실시간 아차사고 통계 및 트렌드 분석' : activeTab === 'workspace' ? '아차사고 통합 분석 및 포스터 생성 솔루션' : activeTab === 'history' ? '과거에 처리된 아차사고 포스터 및 데이터 기록' : '엑셀 데이터 통합 관리 및 분석 인터페이스'}
            </p>
          </div>

          <div className="flex items-center gap-4">
            {!hasKey && (
              <button onClick={handleOpenKey} className="flex items-center gap-2 px-4 py-2 bg-red-50 text-red-600 rounded-xl text-xs font-bold hover:bg-red-100 transition-colors border border-red-100">
                <AlertCircle className="w-4 h-4" /> API Key 설정
              </button>
            )}
          </div>
        </header>

        {/* Workspace Area */}
        <div className="flex-1 overflow-auto p-8 custom-scrollbar">
          <AnimatePresence mode="wait">
            {activeTab === 'dashboard' ? (
              <motion.div 
                key="dashboard"
                initial={{ opacity: 0, y: 20 }}
                animate={{ opacity: 1, y: 0 }}
                exit={{ opacity: 0, y: -20 }}
                className="max-w-[1600px] mx-auto space-y-8"
              >
                {/* Stats Cards */}
                <div className="grid grid-cols-1 md:grid-cols-3 gap-6">
                  <StatCard 
                    title="이번 달 발생 건수" 
                    value={monthlyCases.toString()} 
                    unit="건" 
                    trend={monthlyCases > 0 ? "New" : "0%"} 
                    trendUp={monthlyCases > 0} 
                    icon={<Activity className="w-6 h-6 text-blue-600" />} 
                    color="blue"
                  />
                  <StatCard 
                    title="누적 발굴 사례" 
                    value={totalCases.toLocaleString()} 
                    unit="건" 
                    trend={totalCases > 0 ? "Active" : "0%"} 
                    trendUp={totalCases > 0} 
                    icon={<ShieldCheck className="w-6 h-6 text-emerald-600" />} 
                    color="emerald"
                  />
                  <StatCard 
                    title="고위험 사례 비중" 
                    value={highRiskRatio} 
                    unit="%" 
                    trend={highRiskCount > 0 ? "Alert" : "Safe"} 
                    trendUp={highRiskCount > 0} 
                    icon={<AlertTriangle className="w-6 h-6 text-red-600" />} 
                    color="red"
                  />
                </div>

                {/* Charts Row */}
                <div className="grid grid-cols-1 xl:grid-cols-2 gap-8">
                  {/* Comparison Bar Chart */}
                  <div className="bg-white rounded-[2.5rem] p-10 shadow-sm border border-slate-200">
                    <div className="flex items-center justify-between mb-10">
                      <div>
                        <h3 className="text-lg font-black tracking-tight text-slate-900">월별 아차사고 발생 추이</h3>
                        <p className="text-xs text-slate-400 font-medium mt-1">최근 3개월간의 발생 건수 비교 분석</p>
                      </div>
                      <div className="flex items-center gap-2 px-4 py-2 bg-slate-50 rounded-2xl border border-slate-100">
                        <TrendingDown className="w-4 h-4 text-blue-500" />
                        <span className="text-xs font-black text-blue-600">감소 추세</span>
                      </div>
                    </div>
                    
                    <div className="h-[280px] w-full">
                      <ResponsiveContainer width="100%" height="100%">
                        <BarChart data={dynamicDashboardData} margin={{ top: 20, right: 30, left: 0, bottom: 0 }}>
                          <CartesianGrid strokeDasharray="3 3" vertical={false} stroke="#F1F5F9" />
                          <XAxis 
                            dataKey="month" 
                            axisLine={false} 
                            tickLine={false} 
                            tick={{ fill: '#94A3B8', fontSize: 12, fontWeight: 700 }} 
                            dy={10}
                          />
                          <YAxis 
                            axisLine={false} 
                            tickLine={false} 
                            tick={{ fill: '#94A3B8', fontSize: 12, fontWeight: 700 }} 
                          />
                          <Tooltip 
                            cursor={{ fill: '#F8FAFC' }}
                            contentStyle={{ 
                              borderRadius: '16px', 
                              border: 'none', 
                              boxShadow: '0 10px 15px -3px rgba(0, 0, 0, 0.1)',
                              padding: '12px 16px'
                            }}
                          />
                          <Bar dataKey="count" radius={[8, 8, 0, 0]} barSize={40}>
                            {dynamicDashboardData.map((entry, index) => (
                              <Cell key={`cell-${index}`} fill={entry.color} />
                            ))}
                          </Bar>
                        </BarChart>
                      </ResponsiveContainer>
                    </div>
                  </div>

                  {/* Risk Type Distribution Pie Chart */}
                  <div className="bg-white rounded-[2.5rem] p-10 shadow-sm border border-slate-200">
                    <div className="flex items-center justify-between mb-10">
                      <div>
                        <h3 className="text-lg font-black tracking-tight text-slate-900">재해 유형별 비중</h3>
                        <p className="text-xs text-slate-400 font-medium mt-1">발생한 아차사고의 유형별 분포 분석</p>
                      </div>
                      <div className="flex items-center gap-2 px-4 py-2 bg-slate-50 rounded-2xl border border-slate-100">
                        <Activity className="w-4 h-4 text-slate-400" />
                        <span className="text-xs font-black text-slate-600">유형별 통계</span>
                      </div>
                    </div>

                    <div className="h-[280px] w-full">
                      <ResponsiveContainer width="100%" height="100%">
                        <PieChart>
                          <Pie
                            data={dynamicRiskTypeData}
                            cx="50%"
                            cy="50%"
                            innerRadius={60}
                            outerRadius={100}
                            paddingAngle={5}
                            dataKey="value"
                          >
                            {dynamicRiskTypeData.map((entry, index) => (
                              <Cell key={`cell-${index}`} fill={entry.color} />
                            ))}
                          </Pie>
                          <Tooltip 
                            contentStyle={{ 
                              borderRadius: '16px', 
                              border: 'none', 
                              boxShadow: '0 10px 15px -3px rgba(0, 0, 0, 0.1)',
                              padding: '12px 16px'
                            }}
                          />
                          <Legend 
                            verticalAlign="bottom" 
                            height={36}
                            iconType="circle"
                            formatter={(value) => <span className="text-xs font-bold text-slate-600 ml-1">{value}</span>}
                          />
                        </PieChart>
                      </ResponsiveContainer>
                    </div>
                  </div>
                </div>

                {/* Bottom Row */}
                <div className="grid grid-cols-1 lg:grid-cols-3 gap-8">
                  <div className="lg:col-span-2 bg-white rounded-[2.5rem] p-10 shadow-sm border border-slate-200">
                    <h3 className="text-lg font-black tracking-tight text-slate-900 mb-8">최근 분석 리포트</h3>
                    <div className="space-y-4">
                      {[
                        { title: 'A구역 배관 누수 위험', date: '2024.03.05', status: 'High', color: 'red' },
                        { title: '지게차 작업 반경 미확보', date: '2024.03.04', status: 'Medium', color: 'amber' },
                        { title: '안전모 미착용 사례 적발', date: '2024.03.04', status: 'Low', color: 'blue' },
                      ].map((report, i) => (
                        <div key={i} className="flex items-center justify-between p-5 rounded-2xl bg-slate-50 border border-slate-100 hover:border-slate-300 transition-all cursor-pointer group">
                          <div className="flex items-center gap-4">
                            <div className={`w-10 h-10 rounded-xl bg-${report.color}-100 flex items-center justify-center text-${report.color}-600`}>
                              <AlertCircle className="w-5 h-5" />
                            </div>
                            <div>
                              <div className="text-sm font-black text-slate-900 group-hover:text-blue-600 transition-colors">{report.title}</div>
                              <div className="text-[10px] font-bold text-slate-400 mt-1">{report.date} • ESQ HQ</div>
                            </div>
                          </div>
                          <div className={`px-3 py-1 rounded-full bg-${report.color}-50 border border-${report.color}-100 text-[10px] font-black text-${report.color}-600 uppercase`}>
                            {report.status} Risk
                          </div>
                        </div>
                      ))}
                    </div>
                  </div>

                  <div className="bg-slate-900 rounded-[2.5rem] p-10 shadow-xl text-white relative overflow-hidden">
                    <div className="absolute top-0 right-0 w-40 h-40 bg-blue-600/20 rounded-full blur-3xl -mr-20 -mt-20"></div>
                    <div className="relative z-10">
                      <div className="flex items-center gap-3 mb-6">
                        <div className="w-10 h-10 bg-blue-600 rounded-xl flex items-center justify-center">
                          <Zap className="w-5 h-5 text-white" />
                        </div>
                        <h3 className="text-lg font-black tracking-tight">AI Safety Insight</h3>
                      </div>
                      <div className="space-y-4">
                        <div className="p-4 bg-white/5 rounded-2xl border border-white/10">
                          <div className="text-[10px] font-bold text-blue-400 uppercase mb-1">오늘의 위험 경보</div>
                          <p className="text-xs text-slate-300 leading-relaxed font-medium">
                            최근 3일간 '추락' 관련 아차사고가 20% 증가했습니다. 고소 작업 시 안전고리 체결 확인을 강화하십시오.
                          </p>
                        </div>
                        <div className="p-4 bg-white/5 rounded-2xl border border-white/10">
                          <div className="text-[10px] font-bold text-emerald-400 uppercase mb-1">안전 팁</div>
                          <p className="text-xs text-slate-300 leading-relaxed font-medium">
                            작업 전 TBM(Tool Box Meeting) 시 실제 사례 포스터를 활용하면 전파 효과가 40% 향상됩니다.
                          </p>
                        </div>
                        <button 
                          onClick={() => setActiveTab('workspace')}
                          className="w-full bg-blue-600 hover:bg-blue-500 text-white py-4 rounded-xl font-black text-xs shadow-xl shadow-blue-600/20 transition-all active:scale-95 flex items-center justify-center gap-2"
                        >
                          새로운 분석 시작 <ChevronRight className="w-4 h-4" />
                        </button>
                      </div>
                    </div>
                  </div>
                </div>
              </motion.div>
            ) : activeTab === 'workspace' ? (
              <motion.div 
                key="workspace"
                initial={{ opacity: 0, x: 20 }}
                animate={{ opacity: 1, x: 0 }}
                exit={{ opacity: 0, x: -20 }}
                className="max-w-[1600px] mx-auto flex flex-col lg:flex-row gap-8 items-start"
              >
                {/* Left Control Panel */}
                <div className="w-full lg:w-[420px] shrink-0 flex flex-col gap-6">
                  {/* Upload Card */}
                  <div className="bg-white rounded-[2rem] p-8 shadow-sm border border-slate-200">
                    <div 
                      onClick={() => items.length < 10 && fRef.current?.click()} 
                      onDragOver={e => { e.preventDefault(); setDrag(true); }} 
                      onDragLeave={() => setDrag(false)} 
                      onDrop={e => { e.preventDefault(); setDrag(false); addFiles(e.dataTransfer.files); }}
                      className={`relative group border-2 border-dashed rounded-[1.5rem] p-10 text-center cursor-pointer transition-all duration-500 ${drag ? 'border-blue-500 bg-blue-50 scale-[0.98]' : items.length >= 10 ? 'border-slate-100 opacity-50 cursor-not-allowed' : 'border-slate-200 hover:border-blue-500/40 hover:bg-slate-50'}`}
                    >
                      <div className="w-16 h-16 bg-slate-50 rounded-2xl flex items-center justify-center mx-auto mb-6 group-hover:scale-110 transition-transform duration-500">
                        <Upload className={`w-8 h-8 ${drag ? 'text-blue-500' : 'text-slate-400'}`} />
                      </div>
                      <div className="font-black text-base mb-2 text-slate-900">{items.length >= 10 ? "최대 파일 개수 도달" : "파일 업로드"}</div>
                      <p className="text-xs text-slate-400 font-medium leading-relaxed">
                        PDF 또는 이미지 파일을 끌어다 놓으세요.<br/>
                        최대 10개까지 동시 분석이 가능합니다.
                      </p>
                      <input ref={fRef} type="file" accept=".pdf,.png,.jpg,.jpeg,.webp" multiple className="hidden" onChange={e => { if(e.target.files) addFiles(e.target.files); e.target.value = ""; }} />
                    </div>

                    {/* Queue List */}
                    <AnimatePresence>
                      {items.length > 0 && (
                        <motion.div initial={{ opacity: 0, y: 20 }} animate={{ opacity: 1, y: 0 }} className="mt-10">
                          <div className="flex justify-between items-center mb-4 px-2">
                            <span className="text-xs font-black text-slate-900 uppercase tracking-tight flex items-center gap-2">
                              <div className="w-1.5 h-1.5 bg-blue-600 rounded-full"></div>
                              Processing Queue ({items.length}/10)
                            </span>
                            <button onClick={() => { setItems([]); setPreviewIdx(null); }} className="text-[10px] font-bold text-red-500 hover:underline uppercase tracking-widest">Clear All</button>
                          </div>
                          <div className="space-y-3 max-h-[400px] overflow-y-auto pr-2 custom-scrollbar">
                            {items.map((it, i) => (
                              <motion.div 
                                key={it.id} 
                                layout
                                initial={{ opacity: 0, x: -20 }}
                                animate={{ opacity: 1, x: 0 }}
                                onClick={() => it.status === "done" && setPreviewIdx(i)}
                                className={`group p-4 rounded-2xl border flex items-center gap-4 transition-all duration-300 ${previewIdx === i ? 'bg-slate-900 border-slate-900 text-white shadow-xl shadow-slate-900/20' : 'bg-white border-slate-100 hover:border-slate-300 cursor-pointer shadow-sm'}`}
                              >
                                <div className={`w-12 h-12 shrink-0 rounded-xl flex items-center justify-center text-xl transition-colors ${previewIdx === i ? 'bg-white/10' : it.status === 'done' ? 'bg-green-50' : 'bg-slate-50'}`}>
                                  {it.file?.type?.includes("pdf") ? <FileText className={`w-6 h-6 ${previewIdx === i ? 'text-white' : 'text-slate-400'}`} /> : <Upload className={`w-6 h-6 ${previewIdx === i ? 'text-white' : 'text-slate-400'}`} />}
                                </div>
                                <div className="flex-1 min-w-0">
                                  <div className="text-xs font-black truncate mb-1">{it.displayName}</div>
                                  <div className="flex items-center gap-2">
                                    {it.status === 'done' ? <CheckCircle2 className="w-3 h-3 text-green-500" /> : it.status === 'error' ? <AlertCircle className="w-3 h-3 text-red-500" /> : <Loader2 className="w-3 h-3 text-blue-500 animate-spin" />}
                                    <span className={`text-[10px] font-bold uppercase tracking-tighter ${it.status === 'done' ? 'text-green-500' : it.status === 'error' ? 'text-red-500' : 'text-blue-500'}`}>
                                      {it.status === 'analyzing' ? 'Analyzing...' : it.status === 'generating_images' ? 'Drawing...' : it.status === 'done' ? 'Ready' : it.status === 'error' ? 'Error' : 'Waiting'}
                                    </span>
                                  </div>
                                </div>
                                <button onClick={e => { e.stopPropagation(); const n = items.filter((_, idx) => idx !== i); setItems(n); if(previewIdx === i) setPreviewIdx(null); }} className={`p-2 rounded-lg transition-colors ${previewIdx === i ? 'hover:bg-white/10 text-white/40 hover:text-white' : 'hover:bg-red-50 text-slate-300 hover:text-red-500'}`}>
                                  <Trash2 className="w-4 h-4" />
                                </button>
                              </motion.div>
                            ))}
                          </div>
                        </motion.div>
                      )}
                    </AnimatePresence>

                    {/* Actions */}
                    <div className="mt-10 flex flex-col gap-4">
                      <button 
                        onClick={startAnalysis} 
                        disabled={proc || count("waiting") + count("error") === 0} 
                        className="w-full bg-blue-600 text-white hover:bg-blue-700 py-5 rounded-2xl font-black text-base shadow-xl shadow-blue-600/20 transition-all disabled:opacity-20 disabled:grayscale flex justify-center items-center gap-3 active:scale-[0.98]"
                      >
                        {proc ? <Loader2 className="w-5 h-5 animate-spin" /> : <ShieldCheck className="w-5 h-5" />}
                        {proc ? "분석 중..." : `분석 시작 (${count("waiting") + count("error")}건)`}
                      </button>
                      
                      {count("done") > 0 && (
                        <motion.div initial={{ opacity: 0 }} animate={{ opacity: 1 }} className="grid grid-cols-2 gap-3">
                          <button onClick={downloadAllAsPNG} disabled={pdfLoading} className="bg-white text-slate-900 border border-slate-200 hover:bg-slate-50 py-4 rounded-xl font-bold text-xs shadow-sm transition-all flex justify-center items-center gap-2">
                            <Download className="w-4 h-4" /> PNG 저장
                          </button>
                          <button onClick={downloadAllAsPDF} disabled={pdfLoading} className="bg-white text-slate-900 border border-slate-200 hover:bg-slate-50 py-4 rounded-xl font-bold text-xs shadow-sm transition-all flex justify-center items-center gap-2">
                            <FileText className="w-4 h-4" /> PDF 저장
                          </button>
                          <button onClick={downloadExcel} className="col-span-2 bg-green-600 hover:bg-green-700 text-white py-4 rounded-xl font-bold text-xs shadow-lg shadow-green-600/20 transition-all flex justify-center items-center gap-2">
                            <FileSpreadsheet className="w-4 h-4" /> 엑셀 등록대장 다운로드
                          </button>
                        </motion.div>
                      )}
                    </div>
                  </div>

                  {/* Error Alert */}
                  {err && (
                    <motion.div initial={{ opacity: 0, scale: 0.95 }} animate={{ opacity: 1, scale: 1 }} className="bg-red-50 border border-red-100 p-5 rounded-3xl flex items-start gap-4 text-red-600 shadow-sm">
                      <AlertCircle className="w-5 h-5 shrink-0 mt-0.5" />
                      <div className="flex-1">
                        <div className="text-xs font-black uppercase mb-1">System Error</div>
                        <p className="text-xs font-medium leading-relaxed">{err}</p>
                      </div>
                      <button onClick={() => setErr(null)} className="text-red-400 hover:text-red-600 transition-colors">✕</button>
                    </motion.div>
                  )}
                </div>

                {/* Right Preview Panel */}
                <div className="flex-1 w-full bg-white rounded-[2.5rem] shadow-sm border border-slate-200 flex flex-col min-h-[850px] overflow-hidden">
                  {currentItem && currentItem.data ? (
                    <div className="flex-1 flex flex-col h-full animate-fade-in">
                      {/* Preview Header */}
                      <div className="px-8 py-6 border-b border-slate-100 flex items-center justify-between bg-slate-50/30">
                        <div className="flex items-center gap-4">
                          <div className="w-12 h-12 bg-white rounded-2xl flex items-center justify-center shadow-sm border border-slate-100">
                            <FileText className="w-6 h-6 text-blue-600" />
                          </div>
                          <div>
                            <div className="text-[10px] font-black text-slate-400 uppercase tracking-[0.2em] mb-0.5">Preview Mode</div>
                            <h3 className="text-sm font-black text-slate-900">{currentItem.displayName}</h3>
                          </div>
                        </div>
                        
                        <div className="flex items-center gap-4">
                          <div className="flex items-center gap-1 bg-white shadow-sm border border-slate-200 p-1.5 rounded-2xl">
                            <button onClick={goToPrevPreview} disabled={previewIdx === null || doneIndices.indexOf(previewIdx) === 0} className="p-2 hover:bg-slate-50 disabled:opacity-10 text-slate-600 rounded-xl transition-colors">
                              <ChevronLeft className="w-5 h-5" />
                            </button>
                            <div className="px-4 text-xs font-black text-slate-400 font-mono">
                              {previewIdx !== null ? String(doneIndices.indexOf(previewIdx) + 1).padStart(2, '0') : '00'} / {String(doneIndices.length).padStart(2, '0')}
                            </div>
                            <button onClick={goToNextPreview} disabled={previewIdx === null || doneIndices.indexOf(previewIdx) === doneIndices.length - 1} className="p-2 hover:bg-slate-50 disabled:opacity-10 text-slate-600 rounded-xl transition-colors">
                              <ChevronRight className="w-5 h-5" />
                            </button>
                          </div>
                          <button onClick={() => setPreviewIdx(null)} className="w-10 h-10 flex items-center justify-center text-slate-400 hover:text-slate-900 hover:bg-slate-100 rounded-full transition-all">✕</button>
                        </div>
                      </div>
                      
                      {/* Poster Display */}
                      <div className="flex-1 overflow-auto bg-slate-100/50 p-12 custom-scrollbar flex justify-center items-start">
                        <div className="poster-wrapper">
                          <Poster 
                            data={currentItem.data} 
                            beforeImg={currentItem.beforeImg} 
                            afterImg={currentItem.afterImg} 
                            isGeneratingBefore={currentItem.isGeneratingBefore}
                            isGeneratingAfter={currentItem.isGeneratingAfter}
                            onRegenerateBefore={(customPrompt: string) => previewIdx !== null && regenerateImage(previewIdx, 'before', customPrompt)}
                            onRegenerateAfter={(customPrompt: string) => previewIdx !== null && regenerateImage(previewIdx, 'after', customPrompt)}
                          />
                        </div>
                      </div>

                      {/* Data Table */}
                      {currentItem.excelData && (
                        <div className="p-8 border-t border-slate-100 bg-white">
                          <div className="flex items-center justify-between mb-6">
                            <div className="flex items-center gap-3">
                              <div className="w-1.5 h-4 bg-green-500 rounded-full"></div>
                              <h4 className="text-xs font-black text-slate-900 uppercase tracking-tight">Extracted Registry Intelligence</h4>
                            </div>
                            <div className="flex items-center gap-2 px-3 py-1 bg-green-50 rounded-full border border-green-100">
                              <CheckCircle2 className="w-3 h-3 text-green-600" />
                              <span className="text-[10px] font-black text-green-600 uppercase">AI Verified</span>
                            </div>
                          </div>
                          <div className="overflow-hidden rounded-2xl border border-slate-100 shadow-sm">
                            <table className="w-full text-xs text-left border-collapse">
                              <thead>
                                <tr className="bg-slate-50 border-b border-slate-100 text-slate-500 font-black uppercase tracking-tighter">
                                  <th className="py-4 px-5">Date</th>
                                  <th className="py-4 px-5">Department</th>
                                  <th className="py-4 px-5">Author</th>
                                  <th className="py-4 px-5">Location</th>
                                  <th className="py-4 px-5">Description</th>
                                </tr>
                              </thead>
                              <tbody className="text-slate-600">
                                <tr className="hover:bg-slate-50 transition-colors">
                                  <td className="py-4 px-5 font-mono text-slate-400">{currentItem.excelData.date}</td>
                                  <td className="py-4 px-5 font-bold">{currentItem.excelData.department}</td>
                                  <td className="py-4 px-5 font-bold">{currentItem.excelData.author}</td>
                                  <td className="py-4 px-5 font-bold">{currentItem.excelData.location}</td>
                                  <td className="py-4 px-5 leading-relaxed font-medium">{currentItem.excelData.description}</td>
                                </tr>
                              </tbody>
                            </table>
                          </div>
                        </div>
                      )}
                    </div>
                  ) : (
                    <div className="flex-1 flex flex-col items-center justify-center p-20 text-center">
                      <div className="w-32 h-32 bg-slate-50 rounded-[2.5rem] flex items-center justify-center mb-10 border border-slate-100 shadow-inner group relative overflow-hidden">
                        <div className="absolute inset-0 bg-blue-500/5 opacity-0 group-hover:opacity-100 transition-opacity"></div>
                        <LayoutDashboard className="w-12 h-12 text-slate-300 group-hover:text-blue-500 transition-colors" />
                      </div>
                      <h3 className="text-2xl font-black tracking-tight mb-4 text-slate-900">Intelligence Awaiting Input</h3>
                      <p className="text-sm text-slate-400 max-w-md leading-relaxed font-medium">
                        왼쪽 패널에서 아차사고 보고서 파일을 업로드하고 분석을 시작하세요.<br/>
                        AI가 실시간으로 안전 인사이트를 시각화하고 데이터를 정제합니다.
                      </p>
                      <div className="mt-12 flex flex-wrap justify-center gap-3">
                        <Badge label="AI Visual Analysis" />
                        <Badge label="Automated Poster" />
                        <Badge label="Excel Intelligence" />
                      </div>
                    </div>
                  )}
                </div>
              </motion.div>
            ) : activeTab === 'history' ? (
              <motion.div 
                key="history"
                initial={{ opacity: 0, x: 20 }}
                animate={{ opacity: 1, x: 0 }}
                exit={{ opacity: 0, x: -20 }}
                className="max-w-[1600px] mx-auto space-y-8"
              >
                <div className="flex items-center justify-between mb-8">
                  <div>
                    <h3 className="text-2xl font-black tracking-tight text-slate-900">분석 히스토리</h3>
                    <p className="text-sm text-slate-400 font-medium mt-1">최근 생성된 {history.length}건의 포스터 기록입니다.</p>
                  </div>
                  <button 
                    onClick={() => { setHistory([]); }}
                    className="flex items-center gap-2 px-6 py-3 bg-red-50 text-red-600 rounded-2xl text-xs font-black hover:bg-red-100 transition-all border border-red-100"
                  >
                    <Trash2 className="w-4 h-4" /> 전체 기록 삭제
                  </button>
                </div>

                {history.length === 0 ? (
                  <div className="bg-white rounded-[3rem] border border-slate-200 p-24 flex flex-col items-center justify-center text-center shadow-sm">
                    <div className="w-24 h-24 bg-slate-50 rounded-[2rem] flex items-center justify-center mb-8 border border-slate-100">
                      <History className="w-10 h-10 text-slate-200" />
                    </div>
                    <h4 className="text-xl font-black text-slate-900">저장된 기록이 없습니다</h4>
                    <p className="text-sm text-slate-400 mt-2 max-w-xs leading-relaxed">Workspace에서 아차사고 분석을 진행하면 자동으로 이곳에 기록이 남습니다.</p>
                    <button 
                      onClick={() => setActiveTab('workspace')}
                      className="mt-10 px-8 py-4 bg-slate-900 text-white rounded-2xl font-black text-xs hover:bg-slate-800 transition-all shadow-xl shadow-slate-900/10"
                    >
                      분석 시작하러 가기
                    </button>
                  </div>
                ) : (
                  <div className="space-y-4">
                    {groupedHistory.map((group) => {
                      const isExpanded = expandedFolders.includes(group.month);
                      return (
                        <div key={group.month} className="bg-white rounded-3xl border border-slate-200 overflow-hidden shadow-sm">
                          <div 
                            onClick={() => toggleFolder(group.month)}
                            className="w-full flex items-center justify-between p-6 hover:bg-slate-50 transition-colors cursor-pointer"
                          >
                            <div className="flex items-center gap-4">
                              <div className={`w-12 h-12 rounded-2xl flex items-center justify-center transition-colors ${isExpanded ? 'bg-blue-50 text-blue-600' : 'bg-slate-50 text-slate-400'}`}>
                                {isExpanded ? <FolderOpen className="w-6 h-6" /> : <Folder className="w-6 h-6" />}
                              </div>
                              <div className="text-left">
                                <h4 className="text-base font-black text-slate-900">{group.month}</h4>
                                <p className="text-xs font-bold text-slate-400 mt-0.5">{group.items.length}개의 분석 기록</p>
                              </div>
                            </div>
                            <div className="flex items-center gap-4">
                              <button 
                                onClick={(e) => {
                                  e.stopPropagation();
                                  const headers = [
                                    'No', '발생년도', '발생일', '부서', '작성자', '발굴자', '발생장소', '사고유형', '재해내용', '발생건수', '개선예정일', '개선완료일'
                                  ];
                                  const data = group.items.map((it, idx) => [
                                    idx + 1,
                                    it.excelData?.year || new Date(it.timestamp).getFullYear(),
                                    it.excelData?.date || new Date(it.timestamp).toLocaleDateString(),
                                    it.excelData?.department || it.data?.department || '',
                                    it.excelData?.author || '',
                                    it.excelData?.discoverer || it.excelData?.author || '',
                                    it.excelData?.location || '',
                                    it.excelData?.type || '',
                                    it.excelData?.description || it.data?.summary || '',
                                    it.excelData?.count || 1,
                                    it.excelData?.scheduledDate || it.excelData?.date || new Date(it.timestamp).toLocaleDateString(),
                                    it.excelData?.completionDate || it.excelData?.date || new Date(it.timestamp).toLocaleDateString()
                                  ]);
                                  const ws = XLSX.utils.aoa_to_sheet([headers, ...data]);
                                  const wb = XLSX.utils.book_new();
                                  XLSX.utils.book_append_sheet(wb, ws, "아차사고기록");
                                  XLSX.writeFile(wb, `오영_아차사고_기록_${group.month.replace(' ', '_')}.xlsx`);
                                }}
                                className="px-4 py-2 bg-emerald-50 text-emerald-600 rounded-xl text-[10px] font-black hover:bg-emerald-100 transition-all border border-emerald-100 flex items-center gap-2"
                              >
                                <Download className="w-3 h-3" /> 월간 엑셀 저장
                              </button>
                              <div className={`transition-transform duration-300 ${isExpanded ? 'rotate-180' : ''}`}>
                                <ChevronDown className="w-5 h-5 text-slate-300" />
                              </div>
                            </div>
                          </div>

                          <AnimatePresence>
                            {isExpanded && (
                              <motion.div
                                initial={{ height: 0, opacity: 0 }}
                                animate={{ height: 'auto', opacity: 1 }}
                                exit={{ height: 0, opacity: 0 }}
                                transition={{ duration: 0.3, ease: "easeInOut" }}
                              >
                                <div className="p-6 pt-0 border-t border-slate-100">
                                  <div className="grid grid-cols-1 md:grid-cols-2 lg:grid-cols-3 xl:grid-cols-4 gap-6 mt-6">
                                    {group.items.map((item) => (
                                      <motion.div 
                                        layout
                                        key={item.id}
                                        className="bg-slate-50 rounded-[2rem] border border-slate-100 overflow-hidden shadow-sm hover:shadow-md transition-all group flex flex-col h-full"
                                      >
                                        <div className="p-6 flex flex-col flex-1">
                                          <div className="flex items-center justify-between mb-4">
                                            <div className="flex items-center gap-2">
                                              <div className={`w-2 h-2 rounded-full ${
                                                item.data?.riskLevel === '상' ? 'bg-red-500' : 
                                                item.data?.riskLevel === '중' ? 'bg-amber-500' : 'bg-emerald-500'
                                              }`} />
                                              <span className="text-[10px] font-black text-slate-900 uppercase tracking-tight">
                                                {item.data?.riskLevel || 'N/A'} 위험
                                              </span>
                                            </div>
                                            <span className="text-[9px] font-bold text-slate-400">
                                              {item.excelData?.date || new Date(item.timestamp).toLocaleDateString()}
                                            </span>
                                          </div>
                                          
                                          <div className="mb-4">
                                            <span className="px-2 py-0.5 bg-white text-blue-600 rounded-full text-[8px] font-black uppercase tracking-widest border border-blue-100">
                                              {item.data?.department || 'Department'}
                                            </span>
                                          </div>

                                          <h4 className="text-sm font-black text-slate-900 mb-2 leading-tight">{item.data?.title || 'Untitled Report'}</h4>
                                          <p className="text-[10px] font-medium text-slate-400 line-clamp-3 leading-relaxed mb-6 flex-1">{item.data?.summary}</p>
                                          
                                          <div className="flex gap-2">
                                            <button 
                                              onClick={() => {
                                                // Re-analysis or viewing data is still possible, but images need to be regenerated if needed
                                                // For now, we just show the data in the workspace
                                                setItems(p => [{ ...item, id: `restore_${Date.now()}`, status: 'done', archived: true }, ...p]);
                                                setActiveTab('workspace');
                                                setPreviewIdx(0);
                                              }}
                                              className="flex-1 bg-slate-900 text-white py-3 rounded-xl text-[10px] font-black hover:bg-slate-800 transition-colors shadow-lg"
                                            >
                                              데이터 상세
                                            </button>
                                            <button 
                                              onClick={() => setHistory(h => h.filter(x => x.id !== item.id))}
                                              className="w-10 h-10 bg-white text-red-500 border border-red-100 rounded-xl flex items-center justify-center hover:bg-red-50 transition-colors"
                                            >
                                              <Trash2 className="w-4 h-4" />
                                            </button>
                                          </div>
                                        </div>
                                      </motion.div>
                                    ))}
                                  </div>
                                </div>
                              </motion.div>
                            )}
                          </AnimatePresence>
                        </div>
                      );
                    })}
                  </div>
                )}
              </motion.div>
            ) : (
              <motion.div 
                key="excel"
                initial={{ opacity: 0, x: 20 }}
                animate={{ opacity: 1, x: 0 }}
                exit={{ opacity: 0, x: -20 }}
                className="max-w-[1600px] mx-auto space-y-8"
              >
                <div className="flex flex-col gap-8">
                  <div className="flex items-center justify-between">
                    <div>
                      <h3 className="text-2xl font-black tracking-tight text-slate-900">데이터 관리 센터</h3>
                      <p className="text-sm text-slate-400 font-medium mt-1">분석된 모든 아차사고 데이터를 엑셀로 내보내거나 관리할 수 있습니다.</p>
                    </div>
                    <div className="flex items-center gap-3">
                      <div className="relative">
                        <Search className="absolute left-4 top-1/2 -translate-y-1/2 w-4 h-4 text-slate-400" />
                        <input 
                          type="text"
                          placeholder="데이터 검색..."
                          value={excelSearch}
                          onChange={(e) => setExcelSearch(e.target.value)}
                          className="pl-11 pr-4 py-3 bg-white border border-slate-200 rounded-2xl text-xs font-medium focus:outline-none focus:ring-2 focus:ring-blue-500/20 w-64 transition-all"
                        />
                      </div>
                      <select 
                        value={excelDeptFilter}
                        onChange={(e) => setExcelDeptFilter(e.target.value)}
                        className="px-4 py-3 bg-white border border-slate-200 rounded-2xl text-xs font-black focus:outline-none focus:ring-2 focus:ring-blue-500/20 transition-all"
                      >
                        <option value="All">전체 부서</option>
                        {Array.from(new Set(history.map(h => h.excelData?.department || h.data?.department || 'N/A'))).filter(Boolean).sort().map(dept => (
                          <option key={dept} value={dept}>{dept}</option>
                        ))}
                      </select>
                      <button 
                        onClick={() => {
                          const filtered = history.filter(item => {
                            const searchStr = `${item.data?.title} ${item.data?.summary} ${item.excelData?.author} ${item.excelData?.department} ${item.excelData?.location}`.toLowerCase();
                            const matchesSearch = searchStr.includes(excelSearch.toLowerCase());
                            const matchesDept = excelDeptFilter === 'All' || (item.excelData?.department || item.data?.department) === excelDeptFilter;
                            return matchesSearch && matchesDept;
                          });
                          
                          if (filtered.length === 0) return;

                          const headers = [
                            'No', '발생년도', '발생일', '부서', '작성자', '발굴자', '발생장소', '사고유형', '재해내용', '발생건수', '개선예정일', '개선완료일'
                          ];

                          const data = filtered.map((it, idx) => [
                            idx + 248,
                            it.excelData?.year || new Date(it.timestamp).getFullYear(),
                            it.excelData?.date || new Date(it.timestamp).toLocaleDateString(),
                            it.excelData?.department || it.data?.department || '',
                            it.excelData?.author || '',
                            it.excelData?.discoverer || it.excelData?.author || '',
                            it.excelData?.location || '',
                            it.excelData?.type || '',
                            it.excelData?.description || it.data?.summary || '',
                            it.excelData?.count || 1,
                            it.excelData?.scheduledDate || it.excelData?.date || new Date(it.timestamp).toLocaleDateString(),
                            it.excelData?.completionDate || it.excelData?.date || new Date(it.timestamp).toLocaleDateString()
                          ]);

                          const wsData = [headers, ...data];
                          const ws = XLSX.utils.aoa_to_sheet(wsData);

                          const borderStyle = {
                            top: { style: 'thin' },
                            bottom: { style: 'thin' },
                            left: { style: 'thin' },
                            right: { style: 'thin' }
                          };

                          const headerStyle = {
                            font: { bold: true, color: { rgb: "FFFFFF" } },
                            fill: { fgColor: { rgb: "1E40AF" } },
                            alignment: { horizontal: "center", vertical: "center" },
                            border: borderStyle
                          };

                          const bodyStyle = {
                            alignment: { horizontal: "center", vertical: "center", wrapText: true },
                            border: borderStyle
                          };

                          const range = XLSX.utils.decode_range(ws['!ref'] || 'A1');
                          for (let R = range.s.r; R <= range.e.r; ++R) {
                            for (let C = range.s.c; C <= range.e.c; ++C) {
                              const cellRef = XLSX.utils.encode_cell({ r: R, c: C });
                              if (!ws[cellRef]) continue;
                              if (R === 0) {
                                ws[cellRef].s = headerStyle;
                              } else {
                                if (C === 8) { // 재해내용 column
                                  ws[cellRef].s = {
                                    ...bodyStyle,
                                    alignment: { horizontal: "left", vertical: "center", wrapText: true }
                                  };
                                } else {
                                  ws[cellRef].s = bodyStyle;
                                }
                              }
                            }
                          }

                          ws['!cols'] = [
                            { wch: 6 }, { wch: 8 }, { wch: 12 }, { wch: 15 }, { wch: 10 }, { wch: 10 }, 
                            { wch: 20 }, { wch: 15 }, { wch: 60 }, { wch: 8 }, { wch: 15 }, { wch: 15 }
                          ];
                          ws['!rows'] = Array(wsData.length).fill({ hpt: 60 });
                          ws['!rows'][0] = { hpt: 35 };

                          const wb = XLSX.utils.book_new();
                          XLSX.utils.book_append_sheet(wb, ws, "아차사고발생등록대장");
                          XLSX.writeFile(wb, `오영_아차사고_등록대장_${new Date().toISOString().split('T')[0]}.xlsx`);
                        }}
                        className="flex items-center gap-2 px-6 py-3 bg-green-600 text-white rounded-2xl text-xs font-black hover:bg-green-700 transition-all shadow-lg shadow-green-600/20"
                      >
                        <Download className="w-4 h-4" /> 엑셀 다운로드
                      </button>
                    </div>
                  </div>

                  {/* Excel Stats Summary */}
                  <div className="grid grid-cols-1 md:grid-cols-4 gap-6">
                    <div className="bg-white p-6 rounded-3xl border border-slate-200 shadow-sm">
                      <div className="text-[10px] font-black text-slate-400 uppercase tracking-widest mb-1">전체 데이터</div>
                      <div className="text-2xl font-black text-slate-900">{history.length} <span className="text-xs text-slate-400 font-bold">건</span></div>
                    </div>
                    <div className="bg-white p-6 rounded-3xl border border-slate-200 shadow-sm">
                      <div className="text-[10px] font-black text-red-500 uppercase tracking-widest mb-1">고위험(상)</div>
                      <div className="text-2xl font-black text-red-600">{history.filter(h => h.data?.riskLevel === '상').length} <span className="text-xs text-slate-400 font-bold">건</span></div>
                    </div>
                    <div className="bg-white p-6 rounded-3xl border border-slate-200 shadow-sm">
                      <div className="text-[10px] font-black text-blue-500 uppercase tracking-widest mb-1">이번 달 등록</div>
                      <div className="text-2xl font-black text-blue-600">{monthlyCases} <span className="text-xs text-slate-400 font-bold">건</span></div>
                    </div>
                    <div className="bg-white p-6 rounded-3xl border border-slate-200 shadow-sm">
                      <div className="text-[10px] font-black text-emerald-500 uppercase tracking-widest mb-1">분석 완료율</div>
                      <div className="text-2xl font-black text-emerald-600">100 <span className="text-xs text-slate-400 font-bold">%</span></div>
                    </div>
                  </div>

                  {/* Excel Management Charts */}
                  <div className="grid grid-cols-1 lg:grid-cols-2 gap-8">
                    <div className="bg-white rounded-[2.5rem] p-8 shadow-sm border border-slate-200">
                      <div className="flex items-center justify-between mb-6">
                        <div>
                          <h4 className="text-sm font-black text-slate-900">위험 등급 분포</h4>
                          <p className="text-[10px] text-slate-400 font-medium">전체 데이터의 위험도 비중</p>
                        </div>
                      </div>
                      <div className="h-[200px] w-full">
                        <ResponsiveContainer width="100%" height="100%">
                          <PieChart>
                            <Pie
                              data={[
                                { name: '상', value: history.filter(h => h.data?.riskLevel === '상').length, color: '#EF4444' },
                                { name: '중', value: history.filter(h => h.data?.riskLevel === '중').length, color: '#F59E0B' },
                                { name: '하', value: history.filter(h => h.data?.riskLevel === '하').length, color: '#10B981' },
                              ].filter(d => d.value > 0)}
                              cx="50%"
                              cy="50%"
                              innerRadius={40}
                              outerRadius={70}
                              paddingAngle={5}
                              dataKey="value"
                            >
                              {[
                                { name: '상', color: '#EF4444' },
                                { name: '중', color: '#F59E0B' },
                                { name: '하', color: '#10B981' },
                              ].map((entry, index) => (
                                <Cell key={`cell-${index}`} fill={entry.color} />
                              ))}
                            </Pie>
                            <Tooltip 
                              contentStyle={{ borderRadius: '12px', border: 'none', boxShadow: '0 10px 15px -3px rgba(0, 0, 0, 0.1)' }}
                            />
                            <Legend verticalAlign="middle" align="right" layout="vertical" iconType="circle" />
                          </PieChart>
                        </ResponsiveContainer>
                      </div>
                    </div>

                    <div className="bg-white rounded-[2.5rem] p-8 shadow-sm border border-slate-200">
                      <div className="flex items-center justify-between mb-6">
                        <div>
                          <h4 className="text-sm font-black text-slate-900">부서별 데이터 비중</h4>
                          <p className="text-[10px] text-slate-400 font-medium">전체 부서별 발생 현황 분석</p>
                        </div>
                      </div>
                      <div className="h-[200px] w-full">
                        <ResponsiveContainer width="100%" height="100%">
                          <BarChart data={dynamicDeptData}>
                            <CartesianGrid strokeDasharray="3 3" vertical={false} stroke="#F1F5F9" />
                            <XAxis dataKey="name" axisLine={false} tickLine={false} tick={{ fontSize: 10, fontWeight: 700, fill: '#94A3B8' }} />
                            <YAxis allowDecimals={false} axisLine={false} tickLine={false} tick={{ fontSize: 10, fontWeight: 700, fill: '#94A3B8' }} />
                            <Tooltip contentStyle={{ borderRadius: '12px', border: 'none', boxShadow: '0 10px 15px -3px rgba(0, 0, 0, 0.1)' }} />
                            <Bar dataKey="value" fill="#3B82F6" radius={[4, 4, 0, 0]} barSize={30}>
                              {dynamicDeptData.map((entry, index) => (
                                <Cell key={`cell-${index}`} fill={entry.color} />
                              ))}
                            </Bar>
                          </BarChart>
                        </ResponsiveContainer>
                      </div>
                    </div>
                  </div>

                  <div className="bg-white rounded-[2.5rem] border border-slate-200 shadow-sm overflow-hidden relative">
                    {/* Selection Toolbar */}
                    <AnimatePresence>
                      {selectedItems.length > 0 && (
                        <motion.div 
                          initial={{ y: 50, opacity: 0 }}
                          animate={{ y: 0, opacity: 1 }}
                          exit={{ y: 50, opacity: 0 }}
                          className="absolute bottom-8 left-1/2 -translate-x-1/2 z-20 bg-slate-900 text-white px-8 py-4 rounded-2xl shadow-2xl flex items-center gap-6 border border-white/10"
                        >
                          <span className="text-xs font-black">{selectedItems.length}개 항목 선택됨</span>
                          <div className="w-px h-4 bg-white/20"></div>
                          <button 
                            onClick={() => {
                              setHistory(h => h.filter(item => !selectedItems.includes(item.id)));
                              setSelectedItems([]);
                            }}
                            className="flex items-center gap-2 text-xs font-black text-red-400 hover:text-red-300 transition-colors"
                          >
                            <Trash2 className="w-4 h-4" /> 삭제하기
                          </button>
                        </motion.div>
                      )}
                    </AnimatePresence>

                    <div className="overflow-x-auto">
                      <table className="w-full text-left border-collapse border border-slate-200">
                        <thead>
                          <tr className="bg-slate-50 border-b border-slate-200">
                            <th className="py-3 px-4 border-r border-slate-200 w-12 text-center">
                              <input 
                                type="checkbox" 
                                className="w-4 h-4 rounded border-slate-300 text-blue-600 focus:ring-blue-500"
                                checked={history.length > 0 && selectedItems.length === history.length}
                                onChange={(e) => {
                                  if (e.target.checked) {
                                    setSelectedItems(history.map(h => h.id));
                                  } else {
                                    setSelectedItems([]);
                                  }
                                }}
                              />
                            </th>
                            <th className="py-3 px-4 border-r border-slate-200 text-[11px] font-black text-slate-600 text-center">ID</th>
                            <th className="py-3 px-4 border-r border-slate-200 text-[11px] font-black text-slate-600 text-center">연도</th>
                            <th className="py-3 px-4 border-r border-slate-200 text-[11px] font-black text-slate-600 text-center">발생일자</th>
                            <th className="py-3 px-4 border-r border-slate-200 text-[11px] font-black text-slate-600 text-center">부서</th>
                            <th className="py-3 px-4 border-r border-slate-200 text-[11px] font-black text-slate-600 text-center">발굴자</th>
                            <th className="py-3 px-4 border-r border-slate-200 text-[11px] font-black text-slate-600 text-center">장소</th>
                            <th className="py-3 px-4 border-r border-slate-200 text-[11px] font-black text-slate-600 text-center">유형</th>
                            <th className="py-3 px-4 border-r border-slate-200 text-[11px] font-black text-slate-600 text-center">재해내용</th>
                            <th className="py-3 px-4 border-r border-slate-200 text-[11px] font-black text-slate-600 text-center">건수</th>
                            <th className="py-3 px-4 border-r border-slate-200 text-[11px] font-black text-slate-600 text-center">시작일</th>
                            <th className="py-3 px-4 border-r border-slate-200 text-[11px] font-black text-slate-600 text-center">종료일</th>
                            <th className="py-3 px-4 text-[11px] font-black text-slate-600 text-center">관리</th>
                          </tr>
                        </thead>
                        <tbody>
                          {(() => {
                            const filtered = history.filter(item => {
                              const searchStr = `${item.data?.title} ${item.data?.summary} ${item.excelData?.author} ${item.excelData?.department} ${item.excelData?.location}`.toLowerCase();
                              const matchesSearch = searchStr.includes(excelSearch.toLowerCase());
                              const matchesDept = excelDeptFilter === 'All' || (item.excelData?.department || item.data?.department) === excelDeptFilter;
                              return matchesSearch && matchesDept;
                            });

                            if (filtered.length === 0) {
                              return (
                                <tr>
                                  <td colSpan={13} className="py-32 text-center border-b border-slate-200">
                                    <div className="flex flex-col items-center">
                                      <div className="w-20 h-20 bg-slate-50 rounded-3xl flex items-center justify-center mb-6 border border-slate-100 shadow-inner">
                                        <FileSpreadsheet className="w-10 h-10 text-slate-200" />
                                      </div>
                                      <p className="text-sm text-slate-400 font-bold">검색 결과가 없거나 데이터가 없습니다.</p>
                                    </div>
                                  </td>
                                </tr>
                              );
                            }

                            return filtered.map((item, idx) => (
                              <tr key={item.id} className={`hover:bg-slate-50 transition-colors ${selectedItems.includes(item.id) ? 'bg-blue-50' : ''}`}>
                                <td className="py-3 px-4 border-r border-b border-slate-200 text-center">
                                  <input 
                                    type="checkbox" 
                                    className="w-4 h-4 rounded border-slate-300 text-blue-600 focus:ring-blue-500"
                                    checked={selectedItems.includes(item.id)}
                                    onChange={(e) => {
                                      if (e.target.checked) {
                                        setSelectedItems(prev => [...prev, item.id]);
                                      } else {
                                        setSelectedItems(prev => prev.filter(id => id !== item.id));
                                      }
                                    }}
                                  />
                                </td>
                                <td className="py-3 px-4 border-r border-b border-slate-200 text-[11px] text-slate-600 text-center">{filtered.length - idx}</td>
                                <td className="py-3 px-4 border-r border-b border-slate-200 text-[11px] text-slate-600 text-center">{item.excelData?.year || new Date(item.timestamp).getFullYear()}</td>
                                <td className="py-3 px-4 border-r border-b border-slate-200 text-[11px] text-slate-600 text-center whitespace-nowrap">{item.excelData?.date || new Date(item.timestamp).toLocaleDateString()}</td>
                                <td className="py-3 px-4 border-r border-b border-slate-200 text-[11px] text-slate-600 text-center whitespace-nowrap">{item.excelData?.department || item.data?.department || '-'}</td>
                                <td className="py-3 px-4 border-r border-b border-slate-200 text-[11px] text-slate-600 text-center whitespace-nowrap">{item.excelData?.author || '-'}</td>
                                <td className="py-3 px-4 border-r border-b border-slate-200 text-[11px] text-slate-600 text-center whitespace-nowrap">{item.excelData?.location || '-'}</td>
                                <td className="py-3 px-4 border-r border-b border-slate-200 text-[11px] text-slate-600 text-center whitespace-nowrap">{item.excelData?.type || item.data?.type || '-'}</td>
                                <td className="py-3 px-4 border-r border-b border-slate-200 text-[11px] text-slate-900 font-medium min-w-[300px] leading-relaxed">{item.excelData?.description || item.data?.summary || '-'}</td>
                                <td className="py-3 px-4 border-r border-b border-slate-200 text-[11px] text-slate-600 text-center">{item.excelData?.count || 1}</td>
                                <td className="py-3 px-4 border-r border-b border-slate-200 text-[11px] text-slate-600 text-center whitespace-nowrap">{item.excelData?.startDate || item.excelData?.date || '-'}</td>
                                <td className="py-3 px-4 border-r border-b border-slate-200 text-[11px] text-slate-600 text-center whitespace-nowrap">{item.excelData?.endDate || item.excelData?.date || '-'}</td>
                                <td className="py-3 px-4 border-b border-slate-200 text-center">
                                  <button 
                                    onClick={() => {
                                      setItems(p => [{ ...item, id: `restore_${Date.now()}`, status: 'done', archived: true }, ...p]);
                                      setActiveTab('workspace');
                                      setPreviewIdx(0);
                                    }}
                                    className="text-blue-600 hover:underline text-[11px] font-bold"
                                  >
                                    보기
                                  </button>
                                </td>
                              </tr>
                            ))
                          })()}
                        </tbody>
                      </table>
                    </div>
                  </div>
                </div>
              </motion.div>
            )}
          </AnimatePresence>
        </div>
      </main>
    </div>
  );
}

function SidebarItem({ icon, label, active = false, open = true, onClick }: { icon: React.ReactNode, label: string, active?: boolean, open?: boolean, onClick?: () => void }) {
  return (
    <div 
      onClick={onClick}
      className={`flex items-center gap-4 p-4 rounded-2xl cursor-pointer transition-all duration-300 ${active ? 'bg-blue-600 text-white shadow-lg shadow-blue-600/20' : 'text-slate-400 hover:bg-white/5 hover:text-white'}`}
    >
      <div className="shrink-0">{icon}</div>
      {open && <span className="text-sm font-black tracking-tight">{label}</span>}
    </div>
  );
}

function StatCard({ title, value, unit, trend, trendUp, icon, color }: any) {
  const colorClasses: any = {
    blue: "bg-blue-50 text-blue-600 border-blue-100",
    emerald: "bg-emerald-50 text-emerald-600 border-emerald-100",
    amber: "bg-amber-50 text-amber-600 border-amber-100"
  };

  return (
    <div className="bg-white rounded-[2.5rem] p-8 shadow-sm border border-slate-200 flex flex-col gap-6">
      <div className="flex items-center justify-between">
        <div className={`w-14 h-14 rounded-2xl flex items-center justify-center ${colorClasses[color]}`}>
          {icon}
        </div>
        <div className={`flex items-center gap-1 px-3 py-1 rounded-full text-[10px] font-black ${trendUp ? 'bg-emerald-50 text-emerald-600' : 'bg-red-50 text-red-600'}`}>
          {trendUp ? <TrendingUp className="w-3 h-3" /> : <TrendingDown className="w-3 h-3" />}
          {trend}
        </div>
      </div>
      <div>
        <div className="text-xs font-black text-slate-400 uppercase tracking-widest mb-1">{title}</div>
        <div className="flex items-baseline gap-1">
          <span className="text-4xl font-black text-slate-900 tracking-tighter">{value}</span>
          <span className="text-sm font-bold text-slate-400">{unit}</span>
        </div>
      </div>
    </div>
  );
}

function Badge({ label }: { label: string }) {
  return (
    <div className="px-4 py-2 bg-slate-100 rounded-2xl text-[10px] font-black text-slate-500 uppercase tracking-widest border border-slate-200">
      {label}
    </div>
  );
}

function Calendar() {
  const today = new Date();
  const currentYear = today.getFullYear();
  const currentMonth = today.getMonth();
  const currentDate = today.getDate();

  const daysInMonth = new Date(currentYear, currentMonth + 1, 0).getDate();
  const firstDayOfMonth = new Date(currentYear, currentMonth, 1).getDay();

  const days = [];
  for (let i = 0; i < firstDayOfMonth; i++) {
    days.push(null);
  }
  for (let i = 1; i <= daysInMonth; i++) {
    days.push(i);
  }

  const weekDays = ['일', '월', '화', '수', '목', '금', '토'];

  return (
    <div className="w-full">
      <div className="text-center mb-6">
        <span className="text-2xl font-black text-slate-900">{currentYear}년 {currentMonth + 1}월</span>
      </div>
      <div className="grid grid-cols-7 gap-2">
        {weekDays.map(d => (
          <div key={d} className="text-center text-[10px] font-black text-slate-400 uppercase mb-2">{d}</div>
        ))}
        {days.map((d, i) => (
          <div 
            key={i} 
            className={`
              h-10 flex items-center justify-center rounded-xl text-xs font-bold transition-all
              ${d === null ? '' : 'hover:bg-slate-50 cursor-pointer'}
              ${d === currentDate ? 'bg-blue-600 text-white shadow-lg shadow-blue-600/20' : 'text-slate-600'}
              ${d !== null && (i % 7 === 0) ? 'text-red-500' : ''}
              ${d !== null && (i % 7 === 6) ? 'text-blue-500' : ''}
            `}
          >
            {d}
          </div>
        ))}
      </div>
      <div className="mt-8 pt-6 border-t border-slate-100">
        <div className="flex items-center gap-3">
          <div className="w-2 h-2 rounded-full bg-blue-600"></div>
          <span className="text-[10px] font-black text-slate-900">안전 점검의 날</span>
        </div>
      </div>
    </div>
  );
}
