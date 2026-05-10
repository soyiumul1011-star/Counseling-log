import React, { useState, useEffect, useRef } from 'react';
import { 
  Plus, Download, Upload, Trash2, FileText, Search, Loader2,
  CheckCircle2, Building2, User, Globe, Mail, Phone, DollarSign
} from 'lucide-react';

/**
 * MWC Shanghai 2026 Consultation Log Management Web App
 * Features:
 * 1. Form-based data entry matching the provided PDF template
 * 2. Loading simulation and UI updates
 * 3. Table view for entered data
 * 4. Excel Import/Export using SheetJS (XLSX)
 * 5. Responsive UI with Tailwind CSS
 */

// Load XLSX library from CDN
const loadSheetJS = () => {
  return new Promise((resolve) => {
    if (window.XLSX) return resolve(window.XLSX);
    const script = document.createElement('script');
    script.src = "https://cdnjs.cloudflare.com/ajax/libs/xlsx/0.18.5/xlsx.full.min.js";
    script.onload = () => resolve(window.XLSX);
    document.head.appendChild(script);
  });
};

const App = () => {
  const [logs, setLogs] = useState([]);
  const [loading, setLoading] = useState(false);
  const [showSuccess, setShowSuccess] = useState(false);
  const fileInputRef = useRef(null);

  // Form State
  const [formData, setFormData] = useState({
    companyName: '',
    date: new Date().toISOString().split('T')[0],
    buyerCompany: '',
    country: '',
    buyerName: '',
    buyerPosition: '',
    contact: '',
    email: '',
    content: '',
    consultAmount: '',
    expectedAmount: '',
    contractAmount: '',
    author: '',
    reviewer: ''
  });

  useEffect(() => {
    loadSheetJS();
  }, []);

  const handleInputChange = (e) => {
    const { name, value } = e.target;
    setFormData(prev => ({ ...prev, [name]: value }));
  };

  const handleSubmit = (e) => {
    e.preventDefault();
    setLoading(true);

    // Simulate server processing/loading
    setTimeout(() => {
      const newLog = { ...formData, id: Date.now() };
      setLogs(prev => [newLog, ...prev]);
      setLoading(false);
      setShowSuccess(true);
      
      // Reset Form
      setFormData({
        companyName: '',
        date: new Date().toISOString().split('T')[0],
        buyerCompany: '',
        country: '',
        buyerName: '',
        buyerPosition: '',
        contact: '',
        email: '',
        content: '',
        consultAmount: '',
        expectedAmount: '',
        contractAmount: '',
        author: '',
        reviewer: ''
      });

      setTimeout(() => setShowSuccess(false), 3000);
    }, 1500);
  };

  const deleteLog = (id) => {
    if (window.confirm('해당 기록을 삭제하시겠습니까?')) {
      setLogs(prev => prev.filter(log => log.id !== id));
    }
  };

  const exportToExcel = async () => {
    const XLSX = await loadSheetJS();
    const worksheet = XLSX.utils.json_to_sheet(logs.map(log => ({
      '기업명': log.companyName,
      '일시': log.date,
      '바이어기업명': log.buyerCompany,
      '국가': log.country,
      '바이어이름': log.buyerName,
      '직위': log.buyerPosition,
      '연락처': log.contact,
      '이메일': log.email,
      '상담내용': log.content,
      '상담액(USD)': log.consultAmount,
      '계약예상액(USD)': log.expectedAmount,
      '계약액(USD)': log.contractAmount,
      '작성자': log.author,
      '확인자': log.reviewer
    })));
    
    const workbook = XLSX.utils.book_new();
    XLSX.utils.book_append_sheet(workbook, worksheet, "Consultation Logs");
    XLSX.writeFile(workbook, `MWC_Shanghai_2026_상담일지_${new Date().toISOString().split('T')[0]}.xlsx`);
  };

  const importFromExcel = async (e) => {
    const file = e.target.files[0];
    if (!file) return;

    const XLSX = await loadSheetJS();
    const reader = new FileReader();
    
    reader.onload = (event) => {
      const data = new Uint8Array(event.target.result);
      const workbook = XLSX.read(data, { type: 'array' });
      const sheetName = workbook.SheetNames[0];
      const worksheet = workbook.Sheets[sheetName];
      const json = XLSX.utils.sheet_to_json(worksheet);

      const mappedData = json.map((row, index) => ({
        id: Date.now() + index,
        companyName: row['기업명'] || '',
        date: row['일시'] || '',
        buyerCompany: row['바이어기업명'] || '',
        country: row['국가'] || '',
        buyerName: row['바이어이름'] || '',
        buyerPosition: row['직위'] || '',
        contact: row['연락처'] || '',
        email: row['이메일'] || '',
        content: row['상담내용'] || '',
        consultAmount: row['상담액(USD)'] || '',
        expectedAmount: row['계약예상액(USD)'] || '',
        contractAmount: row['계약액(USD)'] || '',
        author: row['작성자'] || '',
        reviewer: row['확인자'] || ''
      }));

      setLogs(prev => [...mappedData, ...prev]);
    };
    reader.readAsArrayBuffer(file);
  };

  return (
    <div className="min-h-screen bg-slate-50 p-4 md:p-8 font-sans text-slate-900">
      <div className="max-w-6xl mx-auto space-y-8">
        
        {/* Header */}
        <header className="bg-white rounded-2xl shadow-sm border border-slate-200 p-6 flex flex-col md:flex-row justify-between items-center gap-4">
          <div className="flex items-center gap-4">
            <div className="bg-blue-600 p-3 rounded-xl text-white">
              <FileText size={28} />
            </div>
            <div>
              <h1 className="text-xl md:text-2xl font-bold text-slate-800">MWC Shanghai 2026</h1>
              <p className="text-slate-500 text-sm font-medium uppercase tracking-wider">경상북도 전시관 상담 일지 관리 시스템</p>
            </div>
          </div>
          
          <div className="flex gap-2 w-full md:w-auto">
            <button 
              onClick={() => fileInputRef.current.click()}
              className="flex-1 md:flex-none flex items-center justify-center gap-2 px-4 py-2 bg-slate-100 hover:bg-slate-200 text-slate-700 rounded-lg font-medium transition-all"
            >
              <Upload size={18} />
              엑셀 업로드
            </button>
            <input 
              type="file" 
              ref={fileInputRef} 
              onChange={importFromExcel} 
              accept=".xlsx, .xls" 
              className="hidden" 
            />
            <button 
              onClick={exportToExcel}
              disabled={logs.length === 0}
              className="flex-1 md:flex-none flex items-center justify-center gap-2 px-4 py-2 bg-blue-600 hover:bg-blue-700 text-white rounded-lg font-medium transition-all disabled:opacity-50"
            >
              <Download size={18} />
              엑셀 다운로드
            </button>
          </div>
        </header>

        <div className="grid grid-cols-1 lg:grid-cols-12 gap-8">
          
          {/* Input Form */}
          <section className="lg:col-span-5 bg-white rounded-2xl shadow-sm border border-slate-200 overflow-hidden h-fit sticky top-8">
            <div className="bg-slate-50 px-6 py-4 border-b border-slate-200 flex items-center justify-between">
              <h2 className="font-bold text-slate-800 flex items-center gap-2">
                <Plus size={20} className="text-blue-600" />
                신규 상담 등록
              </h2>
            </div>
            
            <form onSubmit={handleSubmit} className="p-6 space-y-6">
              {/* Basic Info */}
              <div className="grid grid-cols-2 gap-4">
                <div className="col-span-2">
                  <label className="block text-xs font-bold text-slate-500 uppercase mb-1">기업명</label>
                  <div className="relative">
                    <Building2 className="absolute left-3 top-2.5 text-slate-400" size={16} />
                    <input 
                      required
                      name="companyName"
                      value={formData.companyName}
                      onChange={handleInputChange}
                      className="w-full pl-10 pr-4 py-2 bg-slate-50 border border-slate-200 rounded-lg focus:ring-2 focus:ring-blue-500 focus:border-transparent outline-none transition-all" 
                      placeholder="자사 기업명"
                    />
                  </div>
                </div>
                <div className="col-span-2">
                  <label className="block text-xs font-bold text-slate-500 uppercase mb-1">일시</label>
                  <input 
                    type="date"
                    name="date"
                    value={formData.date}
                    onChange={handleInputChange}
                    className="w-full px-4 py-2 bg-slate-50 border border-slate-200 rounded-lg focus:ring-2 focus:ring-blue-500 outline-none" 
                  />
                </div>
              </div>

              {/* Buyer Info */}
              <div className="space-y-3 pt-4 border-t border-slate-100">
                <h3 className="text-sm font-bold text-blue-600 flex items-center gap-2 mb-2">
                  <Search size={16} /> 바이어 정보
                </h3>
                <div className="grid grid-cols-2 gap-4">
                  <div className="col-span-1">
                    <label className="block text-xs font-semibold text-slate-500 mb-1">(바이어)기업명</label>
                    <input name="buyerCompany" value={formData.buyerCompany} onChange={handleInputChange} className="w-full px-3 py-2 bg-slate-50 border border-slate-200 rounded-lg" placeholder="회사명" />
                  </div>
                  <div className="col-span-1">
                    <label className="block text-xs font-semibold text-slate-500 mb-1">국가</label>
                    <div className="relative">
                      <Globe size={14} className="absolute left-3 top-3 text-slate-400" />
                      <input name="country" value={formData.country} onChange={handleInputChange} className="w-full pl-9 pr-3 py-2 bg-slate-50 border border-slate-200 rounded-lg" placeholder="KOREA" />
                    </div>
                  </div>
                  <div className="col-span-1">
                    <label className="block text-xs font-semibold text-slate-500 mb-1">이름</label>
                    <div className="relative">
                      <User size={14} className="absolute left-3 top-3 text-slate-400" />
                      <input name="buyerName" value={formData.buyerName} onChange={handleInputChange} className="w-full pl-9 pr-3 py-2 bg-slate-50 border border-slate-200 rounded-lg" placeholder="이름" />
                    </div>
                  </div>
                  <div className="col-span-1">
                    <label className="block text-xs font-semibold text-slate-500 mb-1">직위</label>
                    <input name="buyerPosition" value={formData.buyerPosition} onChange={handleInputChange} className="w-full px-3 py-2 bg-slate-50 border border-slate-200 rounded-lg" placeholder="직급" />
                  </div>
                  <div className="col-span-1">
                    <label className="block text-xs font-semibold text-slate-500 mb-1">연락처</label>
                    <div className="relative">
                      <Phone size={14} className="absolute left-3 top-3 text-slate-400" />
                      <input name="contact" value={formData.contact} onChange={handleInputChange} className="w-full pl-9 pr-3 py-2 bg-slate-50 border border-slate-200 rounded-lg" placeholder="010-0000-0000" />
                    </div>
                  </div>
                  <div className="col-span-1">
                    <label className="block text-xs font-semibold text-slate-500 mb-1">이메일</label>
                    <div className="relative">
                      <Mail size={14} className="absolute left-3 top-3 text-slate-400" />
                      <input type="email" name="email" value={formData.email} onChange={handleInputChange} className="w-full pl-9 pr-3 py-2 bg-slate-50 border border-slate-200 rounded-lg" placeholder="email@com" />
                    </div>
                  </div>
                </div>
              </div>

              {/* Consultation Details */}
              <div className="space-y-3 pt-4 border-t border-slate-100">
                <label className="block text-xs font-bold text-slate-500 uppercase">상담내용 (투자 유치, 계약, 업무협약 등)</label>
                <textarea 
                  name="content"
                  value={formData.content}
                  onChange={handleInputChange}
                  rows="3"
                  className="w-full px-4 py-2 bg-slate-50 border border-slate-200 rounded-lg outline-none focus:ring-2 focus:ring-blue-500"
                  placeholder="주요 상담 내용을 입력하세요..."
                ></textarea>
              </div>

              {/* Financials */}
              <div className="grid grid-cols-3 gap-3">
                <div>
                  <label className="block text-xs font-semibold text-slate-500 mb-1 text-center">상담액 (USD)</label>
                  <div className="relative">
                    <DollarSign size={14} className="absolute left-2 top-3 text-slate-400" />
                    <input type="number" name="consultAmount" value={formData.consultAmount} onChange={handleInputChange} className="w-full pl-7 pr-2 py-2 bg-slate-50 border border-slate-200 rounded-lg text-sm" placeholder="0" />
                  </div>
                </div>
                <div>
                  <label className="block text-xs font-semibold text-slate-500 mb-1 text-center">예상액 (USD)</label>
                  <div className="relative">
                    <DollarSign size={14} className="absolute left-2 top-3 text-slate-400" />
                    <input type="number" name="expectedAmount" value={formData.expectedAmount} onChange={handleInputChange} className="w-full pl-7 pr-2 py-2 bg-slate-50 border border-slate-200 rounded-lg text-sm" placeholder="0" />
                  </div>
                </div>
                <div>
                  <label className="block text-xs font-semibold text-slate-500 mb-1 text-center">계약액 (USD)</label>
                  <div className="relative">
                    <DollarSign size={14} className="absolute left-2 top-3 text-slate-400" />
                    <input type="number" name="contractAmount" value={formData.contractAmount} onChange={handleInputChange} className="w-full pl-7 pr-2 py-2 bg-slate-50 border border-slate-200 rounded-lg text-sm" placeholder="0" />
                  </div>
                </div>
              </div>

              {/* Staff */}
              <div className="grid grid-cols-2 gap-4">
                <div>
                  <label className="block text-xs font-semibold text-slate-500 mb-1">작성자</label>
                  <input name="author" value={formData.author} onChange={handleInputChange} className="w-full px-3 py-2 bg-slate-50 border border-slate-200 rounded-lg" placeholder="이름" />
                </div>
                <div>
                  <label className="block text-xs font-semibold text-slate-500 mb-1">확인자</label>
                  <input name="reviewer" value={formData.reviewer} onChange={handleInputChange} className="w-full px-3 py-2 bg-slate-50 border border-slate-200 rounded-lg" placeholder="이름" />
                </div>
              </div>

              <button 
                type="submit"
                disabled={loading}
                className={`w-full py-4 rounded-xl font-bold text-white shadow-lg transition-all flex items-center justify-center gap-2 ${loading ? 'bg-blue-400' : 'bg-blue-600 hover:bg-blue-700 active:scale-95'}`}
              >
                {loading ? (
                  <Loader2 className="animate-spin" size={24} />
                ) : (
                  <>등록 완료</>
                )}
              </button>
              
              {showSuccess && (
                <div className="flex items-center gap-2 text-emerald-600 justify-center bg-emerald-50 py-2 rounded-lg animate-pulse">
                  <CheckCircle2 size={18} />
                  <span className="text-sm font-bold">성공적으로 등록되었습니다!</span>
                </div>
              )}
            </form>
          </section>

          {/* List Section */}
          <section className="lg:col-span-7 space-y-4">
            <div className="flex items-center justify-between mb-2">
              <h2 className="text-lg font-bold text-slate-800 flex items-center gap-2">
                <FileText size={20} className="text-slate-400" />
                상담 일지 목록
                <span className="bg-slate-200 text-slate-600 text-xs px-2 py-1 rounded-full">{logs.length}</span>
              </h2>
            </div>

            {logs.length === 0 ? (
              <div className="bg-white rounded-2xl border-2 border-dashed border-slate-200 p-12 text-center">
                <div className="bg-slate-100 w-16 h-16 rounded-full flex items-center justify-center mx-auto mb-4">
                  <Search size={32} className="text-slate-400" />
                </div>
                <p className="text-slate-500 font-medium">등록된 상담 기록이 없습니다.</p>
                <p className="text-slate-400 text-sm mt-1">왼쪽 폼을 작성하거나 엑셀 파일을 업로드하세요.</p>
              </div>
            ) : (
              <div className="bg-white rounded-2xl shadow-sm border border-slate-200 overflow-hidden">
                <div className="overflow-x-auto">
                  <table className="w-full text-left border-collapse">
                    <thead>
                      <tr className="bg-slate-50 text-slate-500 text-xs font-bold uppercase tracking-wider">
                        <th className="px-6 py-4">기업 / 일시</th>
                        <th className="px-6 py-4">바이어 / 국가</th>
                        <th className="px-6 py-4">상담 내용</th>
                        <th className="px-6 py-4 text-right">계약액(USD)</th>
                        <th className="px-6 py-4 text-center">관리</th>
                      </tr>
                    </thead>
                    <tbody className="divide-y divide-slate-100">
                      {logs.map((log) => (
                        <tr key={log.id} className="hover:bg-slate-50 transition-colors group">
                          <td className="px-6 py-4">
                            <div className="font-bold text-slate-800">{log.companyName}</div>
                            <div className="text-xs text-slate-500">{log.date}</div>
                          </td>
                          <td className="px-6 py-4">
                            <div className="font-medium text-slate-700">{log.buyerCompany || log.buyerName}</div>
                            <div className="text-xs text-slate-400 flex items-center gap-1">
                              <Globe size={10} /> {log.country || '-'}
                            </div>
                          </td>
                          <td className="px-6 py-4 max-w-[200px]">
                            <p className="text-sm text-slate-600 truncate" title={log.content}>
                              {log.content || '-'}
                            </p>
                          </td>
                          <td className="px-6 py-4 text-right font-mono font-bold text-blue-600">
                            ${Number(log.contractAmount || 0).toLocaleString()}
                          </td>
                          <td className="px-6 py-4 text-center">
                            <button 
                              onClick={() => deleteLog(log.id)}
                              className="p-2 text-slate-400 hover:text-red-500 hover:bg-red-50 rounded-lg transition-all"
                            >
                              <Trash2 size={18} />
                            </button>
                          </td>
                        </tr>
                      ))}
                    </tbody>
                  </table>
                </div>
              </div>
            )}
          </section>
        </div>
      </div>

      {/* Loading Overlay */}
      {loading && (
        <div className="fixed inset-0 bg-white/80 backdrop-blur-sm z-50 flex flex-col items-center justify-center animate-in fade-in duration-300">
          <div className="bg-white p-8 rounded-3xl shadow-2xl flex flex-col items-center gap-6 border border-slate-100">
            <div className="relative">
              <Loader2 className="animate-spin text-blue-600" size={64} strokeWidth={1.5} />
              <div className="absolute inset-0 flex items-center justify-center">
                <FileText size={24} className="text-blue-200" />
              </div>
            </div>
            <div className="text-center">
              <h3 className="text-xl font-bold text-slate-800">상담 정보를 처리 중입니다</h3>
              <p className="text-slate-500 mt-2">잠시만 기다려 주세요...</p>
            </div>
          </div>
        </div>
      )}
    </div>
  );
};

export default App;
