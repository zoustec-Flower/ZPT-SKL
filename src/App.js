import React, { useState, useEffect, useMemo } from 'react';
import { 
  Plus, 
  Upload, 
  FileSpreadsheet, 
  FileText, 
  Trash2, 
  Edit, 
  AlertTriangle, 
  Search,
  X,
  Save,
  Users,
  Loader,
  Layout,
  Target
} from 'lucide-react';

// --- Constants & Config ---

const STATUS_LEVELS = [
  { label: '不知曉 (Unaware)', value: 'Unaware', score: 1, color: 'text-gray-500 bg-gray-100' },
  { label: '反對 (Resistant)', value: 'Resistant', score: 0, color: 'text-red-700 bg-red-100 border-red-200' },
  { label: '中立 (Neutral)', value: 'Neutral', score: 2, color: 'text-slate-600 bg-slate-100' },
  { label: '支持 (Supportive)', value: 'Supportive', score: 3, color: 'text-emerald-600 bg-emerald-100' },
  { label: '領導 (Leading)', value: 'Leading', score: 4, color: 'text-blue-600 bg-blue-100 border-blue-200' },
];

// 新增：公司對利害關係人的影響力等級
const INFLUENCE_LEVELS = [
  { label: '高 (High)', value: 'High', color: 'bg-purple-100 text-purple-700 border-purple-200' },
  { label: '中 (Medium)', value: 'Medium', color: 'bg-blue-50 text-blue-600 border-blue-100' },
  { label: '低 (Low)', value: 'Low', color: 'bg-slate-50 text-slate-500 border-slate-200' },
];

// --- Helpers ---

const mapTextToStatus = (text) => {
  if (!text) return 'Unaware';
  const t = text.toString();
  if (t.includes('反對')) return 'Resistant';
  if (t.includes('中立')) return 'Neutral';
  if (t.includes('支持')) return 'Supportive';
  if (t.includes('領導')) return 'Leading';
  if (t.includes('不知曉')) return 'Unaware';
  if (t.includes('滿意')) return 'Supportive'; 
  return 'Neutral'; 
};

// 新增：解析影響力文字
const mapTextToInfluence = (text) => {
    if (!text) return 'Low';
    const t = text.toString().toLowerCase();
    if (t.includes('高') || t.includes('high')) return 'High';
    if (t.includes('中') || t.includes('medium')) return 'Medium';
    if (t.includes('低') || t.includes('low')) return 'Low';
    return 'Low';
};

const getCurrentDateString = () => {
    const d = new Date();
    const year = d.getFullYear();
    const month = String(d.getMonth() + 1).padStart(2, '0');
    const day = String(d.getDate()).padStart(2, '0');
    return `${year}${month}${day}`;
};

export default function StakeholderRegister() {
  // --- State ---
  const [stakeholders, setStakeholders] = useState([]);
  const [projectName, setProjectName] = useState('未命名專案');
  const [showModal, setShowModal] = useState(false);
  const [editingId, setEditingId] = useState(null);
  const [searchTerm, setSearchTerm] = useState('');
  const [isExcelReady, setIsExcelReady] = useState(false);
  
  // Form State
  const [formData, setFormData] = useState({
    id: '',
    name: '',
    organization: '',
    interests: '',
    currentStatus: 'Neutral',
    desiredStatus: 'Supportive',
    influenceLevel: 'Low', // 新增欄位初始值
    strategy: '',
    needs: '', 
    frequency: '', 
    detailLevel: '', 
    isKeyRole: false
  });

  // --- Effects ---

  useEffect(() => {
    // 強制載入 xlsx-js-style，解決匯出時沒有背景色的問題
    const loadStyleLib = () => {
        const script = document.createElement('script');
        script.src = "https://cdn.jsdelivr.net/npm/xlsx-js-style@1.2.0/dist/xlsx.min.js";
        script.async = true;
        script.onload = () => {
            console.log("XLSX with Style support loaded");
            setIsExcelReady(true);
        };
        document.body.appendChild(script);
    };

    loadStyleLib();
  }, []);

  useEffect(() => {
    document.title = `${projectName}-利害關係人登錄表-${getCurrentDateString()}`;
  }, [projectName]);

  // --- Logic ---

  const generateNextId = () => {
    const maxNum = stakeholders.reduce((max, curr) => {
      const parts = curr.id.split(/[-_]/); 
      const numStr = parts.find(p => !isNaN(parseInt(p))); 
      const num = numStr ? parseInt(numStr) : 0;
      return num > max ? num : max;
    }, 0);
    return `S-${String(maxNum + 1).padStart(2, '0')}`;
  };

  const getStatusScore = (statusVal) => {
    return STATUS_LEVELS.find(s => s.value === statusVal)?.score || 0;
  };

  const getRiskLevel = (stakeholder) => {
    const currentScore = getStatusScore(stakeholder.currentStatus);
    const desiredScore = getStatusScore(stakeholder.desiredStatus);
    
    if (stakeholder.isKeyRole && stakeholder.currentStatus === 'Resistant') return 'critical';
    
    if (stakeholder.currentStatus === 'Resistant') return 'high';
    if (stakeholder.isKeyRole && (desiredScore - currentScore) >= 2) return 'high';
    
    if ((desiredScore - currentScore) >= 2) return 'medium';

    return 'normal';
  };

  const getRowStyle = (riskLevel) => {
    switch (riskLevel) {
      case 'critical': return 'bg-red-50 border-l-4 border-red-600 hover:bg-red-100'; 
      case 'high': return 'bg-orange-50 border-l-4 border-orange-400 hover:bg-orange-100'; 
      case 'medium': return 'bg-yellow-50 border-l-4 border-yellow-300 hover:bg-yellow-100'; 
      default: return 'bg-white border-l-4 border-transparent hover:bg-slate-50';
    }
  };

  // --- Handlers ---

  const handleFileUpload = async (event) => {
    const file = event.target.files[0];
    if (!file || !window.XLSX) return;

    try {
      const data = await file.arrayBuffer();
      const workbook = window.XLSX.read(data);
      const firstSheetName = workbook.SheetNames[0];
      const worksheet = workbook.Sheets[firstSheetName];
      const jsonData = window.XLSX.utils.sheet_to_json(worksheet, { defval: "" });

      if (jsonData.length === 0) {
        alert("檔案內容為空或無法讀取");
        return;
      }

      let currentMaxId = stakeholders.length;

      const newStakeholders = jsonData.map((row, index) => {
        // --- 修正重點：同時比對「有空格」與「無空格」的欄位名稱 ---
        
        const rawId = row['ID'] || row['編號'] || '';
        
        const name = row['姓名/職稱(Name/Role)'] || row['姓名/職稱 (Name/Role)'] || row['姓名/職稱'] || row['姓名'] || 'Unknown';
        
        const org = row['組織單位(Organization)'] || row['組織單位 (Organization)'] || row['組織單位'] || row['組織'] || '';
        
        const interests = row['關注點與痛點(Interests & Pain Points)'] || row['關注點與痛點 (Interests & Pain Points)'] || row['關注點與痛點'] || row['關注點'] || '';
        
        const statusStr = row['參與狀態(C→D)'] || row['參與狀態 (C→D)'] || row['參與狀態評估(C→D)'] || row['參與狀態評估 (C→D)'] || row['參與狀態評估'] || row['參與狀態'] || '';

        // 新增：讀取影響力欄位
        const influenceStr = row['本公司影響力(Influence)'] || row['本公司影響力'] || row['影響力'] || '';
        
        const strategy = row['管理與行動策略(Strategy & Action)'] || row['管理與行動策略 (Strategy & Action)'] || row['管理與行動策略'] || row['行動策略'] || '';
        
        const needs = row['溝通需求(Needs)'] || row['溝通需求 (Needs)'] || row['溝通需求'] || '';
        
        const frequency = row['溝通管道/頻率(Channel & Freq)'] || row['溝通管道/頻率 (Channel & Freq)'] || row['溝通管道/頻率'] || '';
        
        const detailLevel = row['詳細程度(Detail Level)'] || row['詳細程度 (Detail Level)'] || row['詳細程度'] || '';

        // Auto-detect Key Role
        let isKey = false;
        const combinedText = (name + org).toLowerCase();
        // 增加新的關鍵字: 業主代表, pm, 專案經理
        if (combinedText.match(/長官|決策|業主|權威|sponsor|owner|director|head|vp|pm|專案經理/)) {
            isKey = true;
        }

        // Parse Status
        let currentS = 'Neutral';
        let desiredS = 'Supportive';
        if (statusStr.includes('→') || statusStr.includes('->')) {
          const parts = statusStr.split(/→|->/);
          currentS = mapTextToStatus(parts[0]);
          desiredS = mapTextToStatus(parts[1]);
        } else {
            currentS = mapTextToStatus(statusStr);
        }

        const finalId = rawId ? rawId : `S-${String(currentMaxId + index + 1).padStart(2, '0')}`;

        return {
          id: finalId,
          name,
          organization: org,
          interests,
          currentStatus: currentS,
          desiredStatus: desiredS,
          influenceLevel: mapTextToInfluence(influenceStr), // 處理影響力
          strategy,
          needs,
          frequency,
          detailLevel,
          isKeyRole: isKey
        };
      });

      setStakeholders(prev => [...prev, ...newStakeholders]);
      
      event.target.value = null;

    } catch (error) {
      console.error("Excel import error:", error);
      alert("匯入失敗，請確認檔案格式");
    }
  };

  const handleSave = () => {
    if (editingId) {
      setStakeholders(prev => prev.map(s => s.id === editingId ? { ...formData, id: editingId } : s));
    } else {
      const newId = formData.id.trim() || generateNextId();
      setStakeholders(prev => [...prev, { ...formData, id: newId }]);
    }
    closeModal();
  };

  const handleDelete = (id) => {
    if (confirm('確定要刪除此利害關係人嗎？')) {
      setStakeholders(prev => prev.filter(s => s.id !== id));
    }
  };

  const openModal = (stakeholder = null) => {
    if (stakeholder) {
      setEditingId(stakeholder.id);
      setFormData({ ...stakeholder });
    } else {
      setEditingId(null);
      setFormData({
        id: generateNextId(),
        name: '',
        organization: '',
        interests: '● 關注點：\n● 痛點：',
        currentStatus: 'Neutral',
        desiredStatus: 'Supportive',
        influenceLevel: 'Low', // 預設值
        strategy: '',
        needs: '',
        frequency: '',
        detailLevel: '',
        isKeyRole: false
      });
    }
    setShowModal(true);
  };

  const closeModal = () => {
    setShowModal(false);
    setEditingId(null);
  };

  const exportExcel = () => {
    if (!window.XLSX) {
      alert("Excel 匯出功能尚未載入完成");
      return;
    }
    
    // Prepare Data
    const exportData = stakeholders.map(s => ({
      'ID': s.id,
      '姓名/職稱(Name/Role)': s.name,
      '組織單位(Organization)': s.organization,
      '關注點與痛點(Interests & Pain Points)': s.interests,
      '參與狀態(C→D)': `${STATUS_LEVELS.find(l=>l.value===s.currentStatus)?.label.split(' ')[0]} → ${STATUS_LEVELS.find(l=>l.value===s.desiredStatus)?.label.split(' ')[0]}`,
      '本公司影響力(Influence)': INFLUENCE_LEVELS.find(i => i.value === s.influenceLevel)?.label, // 匯出新增欄位
      '管理與行動策略(Strategy & Action)': s.strategy,
      '溝通需求(Needs)': s.needs,
      '溝通管道/頻率(Channel & Freq)': s.frequency,
      '詳細程度(Detail Level)': s.detailLevel,
      '備註': s.isKeyRole ? '[關鍵角色]' : ''
    }));

    const ws = window.XLSX.utils.json_to_sheet(exportData);
    
    const range = window.XLSX.utils.decode_range(ws['!ref']);

    for (let R = range.s.r + 1; R <= range.e.r; ++R) {
        const dataIndex = R - 1;
        if (dataIndex >= stakeholders.length) break;
        
        const person = stakeholders[dataIndex];
        const risk = getRiskLevel(person);
        let rowColor = null;
        
        if (risk === 'critical') rowColor = "FFCCCC"; // Light Red
        else if (risk === 'high') rowColor = "FFE5CC"; // Light Orange
        else if (risk === 'medium') rowColor = "FFFFCC"; // Light Yellow
        
        if (rowColor) {
            for (let C = range.s.c; C <= range.e.c; ++C) {
                const cellRef = window.XLSX.utils.encode_cell({c: C, r: R});
                if (!ws[cellRef]) ws[cellRef] = { t: 's', v: '' };
                if (!ws[cellRef].s) ws[cellRef].s = {};
                ws[cellRef].s.fill = {
                    fgColor: { rgb: rowColor }
                };
            }
        }
    }
    
    const wscols = [
        {wch: 10}, 
        {wch: 25}, 
        {wch: 20}, 
        {wch: 35}, 
        {wch: 30}, // 參與狀態寬度調整
        {wch: 15}, // 新增影響力欄位寬度
        {wch: 40}, 
        {wch: 20}, 
        {wch: 20}, 
        {wch: 15}, 
        {wch: 15}  
    ];
    ws['!cols'] = wscols;

    const wb = window.XLSX.utils.book_new();
    window.XLSX.utils.book_append_sheet(wb, ws, "Stakeholders");
    
    const filename = `${projectName}-利害關係人登錄表-${getCurrentDateString()}.xlsx`;
    window.XLSX.writeFile(wb, filename);
  };

  const printPDF = () => {
    window.print();
  };

  const filteredStakeholders = useMemo(() => {
    return stakeholders.filter(s => 
      s.name.toLowerCase().includes(searchTerm.toLowerCase()) ||
      s.organization.toLowerCase().includes(searchTerm.toLowerCase()) ||
      s.strategy.toLowerCase().includes(searchTerm.toLowerCase())
    );
  }, [stakeholders, searchTerm]);

  return (
    <div className="min-h-screen bg-slate-50 text-slate-800 font-sans print:bg-white">
      {/* Top Bar */}
      <div className="bg-white shadow-sm border-b sticky top-0 z-10 print:hidden">
        <div className="max-w-[1400px] mx-auto px-4 py-4">
          
          <div className="flex flex-col md:flex-row justify-between items-start md:items-center gap-4 mb-4">
            <div className="flex items-center gap-2">
              <div className="p-2 bg-blue-600 rounded-lg text-white">
                  <Layout className="h-6 w-6" />
              </div>
              <div>
                <h1 className="text-xl font-bold text-slate-800">專案利害關係人登錄總表</h1>
                <p className="text-xs text-slate-400 font-mono">Stakeholder Register Master List</p>
              </div>
            </div>

            <div className="flex items-center gap-3 w-full md:w-auto bg-slate-50 p-2 rounded-lg border border-slate-200">
                <span className="text-sm font-bold text-slate-500 whitespace-nowrap">專案名稱 :</span>
                <input 
                    type="text" 
                    value={projectName}
                    onChange={(e) => setProjectName(e.target.value)}
                    className="bg-white border border-slate-300 text-slate-800 text-sm rounded px-3 py-1.5 focus:ring-2 focus:ring-blue-500 outline-none font-bold w-full md:w-64"
                    placeholder="請輸入專案名稱..."
                />
            </div>
          </div>

          <div className="flex flex-col md:flex-row gap-3 items-center justify-between">
             <div className="relative w-full md:w-80">
                <Search className="absolute left-2.5 top-2.5 h-4 w-4 text-slate-400" />
                <input 
                  type="text"
                  placeholder="搜尋姓名、組織、策略..."
                  className="pl-9 pr-4 py-2 w-full border rounded-lg text-sm focus:ring-2 focus:ring-blue-500 outline-none shadow-sm"
                  value={searchTerm}
                  onChange={(e) => setSearchTerm(e.target.value)}
                />
              </div>

             <div className="flex flex-wrap gap-2 items-center justify-end w-full md:w-auto">
                <label className={`flex items-center gap-2 px-3 py-1.5 bg-white border rounded-md cursor-pointer hover:bg-slate-50 shadow-sm text-slate-700 text-sm font-medium transition-colors ${!isExcelReady ? 'opacity-50 cursor-not-allowed' : ''}`}>
                    {isExcelReady ? <Upload className="h-4 w-4 text-blue-600" /> : <Loader className="h-4 w-4 animate-spin" />}
                    <span>匯入 (Excel/CSV)</span>
                    <input type="file" accept=".xlsx, .xls, .csv" className="hidden" onChange={handleFileUpload} disabled={!isExcelReady} />
                </label>
                
                <button onClick={exportExcel} disabled={!isExcelReady} className="flex items-center gap-2 px-3 py-1.5 bg-white border rounded-md hover:bg-slate-50 shadow-sm text-slate-700 text-sm font-medium transition-colors">
                    <FileSpreadsheet className="h-4 w-4 text-green-600" />
                    <span>匯出 Excel</span>
                </button>
                
                <button onClick={printPDF} className="flex items-center gap-2 px-3 py-1.5 bg-white border rounded-md hover:bg-slate-50 shadow-sm text-slate-700 text-sm font-medium transition-colors">
                    <FileText className="h-4 w-4 text-red-600" />
                    <span>列印 PDF</span>
                </button>

                <div className="w-px h-6 bg-slate-300 mx-1"></div>

                <button 
                    onClick={() => openModal()}
                    className="flex items-center gap-2 px-4 py-1.5 bg-blue-600 text-white rounded-md hover:bg-blue-700 shadow-sm text-sm font-medium transition-colors"
                >
                    <Plus className="h-4 w-4" />
                    <span>新增人員</span>
                </button>
             </div>
          </div>
        </div>
      </div>

      <div className="max-w-[1400px] mx-auto px-4 py-6">
        
        <div className="hidden print:block mb-6">
            <h1 className="text-2xl font-bold text-center text-slate-900">{projectName} - 利害關係人登錄總表</h1>
            <p className="text-right text-sm text-slate-500 mt-2">列印日期: {new Date().toLocaleDateString()}</p>
        </div>
        
        {stakeholders.length === 0 ? (
          <div className="text-center py-24 bg-white rounded-xl border-2 border-dashed border-slate-300">
            <div className="bg-slate-100 w-20 h-20 rounded-full flex items-center justify-center mx-auto mb-4">
                <Users className="h-10 w-10 text-slate-400" />
            </div>
            <h3 className="text-lg font-bold text-slate-700">尚未建立資料</h3>
            <p className="text-slate-500 mb-6 mt-2">匯入 CSV/Excel 或手動建立清單</p>
            <button 
              onClick={() => openModal()}
              className="px-6 py-2.5 bg-blue-600 text-white rounded-lg hover:bg-blue-700 transition-colors shadow font-medium"
            >
              建立第一筆資料
            </button>
          </div>
        ) : (
          <div className="overflow-x-auto bg-white rounded-lg shadow ring-1 ring-black ring-opacity-5 print:shadow-none print:ring-0">
            <table className="min-w-full divide-y divide-slate-300 text-sm">
              <thead className="bg-slate-50 print:bg-slate-100">
                <tr>
                  <th scope="col" className="py-3 pl-4 pr-2 text-left font-bold text-slate-600 whitespace-nowrap w-20">ID</th>
                  <th scope="col" className="px-2 py-3 text-left font-bold text-slate-600 w-48">姓名/職稱 & 組織</th>
                  <th scope="col" className="px-2 py-3 text-left font-bold text-slate-600 min-w-[200px]">關注點與痛點</th>
                  <th scope="col" className="px-2 py-3 text-left font-bold text-slate-600 w-40">參與狀態評估</th>
                  {/* 新增表頭：影響力 */}
                  <th scope="col" className="px-2 py-3 text-left font-bold text-slate-600 w-24">本公司影響力</th>
                  <th scope="col" className="px-2 py-3 text-left font-bold text-slate-600 min-w-[200px]">管理與行動策略</th>
                  <th scope="col" className="px-2 py-3 text-left font-bold text-slate-600 min-w-[150px] print:hidden lg:table-cell">溝通需求 & 頻率</th>
                  <th scope="col" className="relative py-3 pl-2 pr-4 text-right print:hidden w-16">
                    <span className="sr-only">Actions</span>
                  </th>
                </tr>
              </thead>
              <tbody className="divide-y divide-slate-200 bg-white">
                {filteredStakeholders.map((person) => {
                  const riskLevel = getRiskLevel(person);
                  const rowClass = getRowStyle(riskLevel);
                  const influenceConfig = INFLUENCE_LEVELS.find(i => i.value === person.influenceLevel) || INFLUENCE_LEVELS[2];
                  
                  return (
                    <tr key={person.id} className={`${rowClass} transition-colors duration-150`}>
                      <td className="whitespace-nowrap py-3 pl-4 pr-2 align-top text-xs font-mono font-bold text-slate-500">
                        {person.id}
                        {riskLevel === 'critical' && (
                          <div className="mt-1 flex items-center gap-1 text-red-600 font-bold">
                            <AlertTriangle className="h-3 w-3" />
                            <span className="text-[10px]">高風險</span>
                          </div>
                        )}
                      </td>
                      <td className="px-2 py-3 align-top">
                        <div className="font-bold text-slate-900 text-base">{person.name}</div>
                        <div className="text-slate-500 text-xs font-medium mt-0.5">{person.organization}</div>
                        {person.isKeyRole && (
                          <span className="inline-block mt-1 px-1.5 py-0.5 rounded bg-indigo-50 text-indigo-700 text-[10px] font-bold border border-indigo-100">
                            關鍵角色
                          </span>
                        )}
                      </td>
                      <td className="px-2 py-3 text-slate-600 leading-relaxed align-top whitespace-pre-wrap">
                        {person.interests}
                      </td>
                      <td className="px-2 py-3 align-top">
                        <div className="flex flex-col gap-1.5">
                           <div className={`text-xs px-2 py-1 rounded border w-fit font-medium flex items-center justify-between gap-2 min-w-[85px] ${STATUS_LEVELS.find(s => s.value === person.currentStatus)?.color}`}>
                             <span className="opacity-70">現:</span>
                             <span>{STATUS_LEVELS.find(s => s.value === person.currentStatus)?.label.split(' ')[0]}</span>
                           </div>
                           <div className="text-slate-300 pl-4 text-xs">↓</div>
                           <div className={`text-xs px-2 py-1 rounded border w-fit font-medium flex items-center justify-between gap-2 min-w-[85px] ${STATUS_LEVELS.find(s => s.value === person.desiredStatus)?.color}`}>
                             <span className="opacity-70">望:</span>
                             <span>{STATUS_LEVELS.find(s => s.value === person.desiredStatus)?.label.split(' ')[0]}</span>
                           </div>
                        </div>
                      </td>
                      {/* 新增欄位內容：影響力 */}
                      <td className="px-2 py-3 align-top">
                         <span className={`inline-flex items-center px-2 py-1 rounded-md border text-xs font-bold ${influenceConfig.color}`}>
                             <Target className="w-3 h-3 mr-1" />
                             {influenceConfig.label.split(' ')[0]}
                         </span>
                      </td>
                      <td className="px-2 py-3 text-slate-600 leading-relaxed align-top whitespace-pre-wrap">
                        {person.strategy}
                      </td>
                      <td className="px-2 py-3 align-top text-xs text-slate-500 print:hidden lg:table-cell">
                        {person.needs && (
                            <div className="mb-2">
                                <span className="font-bold text-slate-600 block mb-0.5">需求:</span>
                                {person.needs}
                            </div>
                        )}
                        {(person.frequency || person.detailLevel) && (
                            <div className="flex flex-wrap gap-1">
                                {person.frequency && <span className="px-1.5 py-0.5 bg-slate-100 rounded border border-slate-200">{person.frequency}</span>}
                                {person.detailLevel && <span className="px-1.5 py-0.5 bg-slate-100 rounded border border-slate-200">{person.detailLevel}</span>}
                            </div>
                        )}
                      </td>
                      <td className="relative py-3 pl-2 pr-4 text-right align-top print:hidden">
                        <div className="flex justify-end gap-1">
                          <button onClick={() => openModal(person)} className="text-blue-600 hover:text-blue-900 p-1.5 hover:bg-blue-50 rounded transition-colors" title="編輯">
                            <Edit className="h-4 w-4" />
                          </button>
                          <button onClick={() => handleDelete(person.id)} className="text-red-400 hover:text-red-600 p-1.5 hover:bg-red-50 rounded transition-colors" title="刪除">
                            <Trash2 className="h-4 w-4" />
                          </button>
                        </div>
                      </td>
                    </tr>
                  );
                })}
              </tbody>
            </table>
          </div>
        )}
      </div>

      {showModal && (
        <div className="fixed inset-0 z-50 overflow-y-auto print:hidden" aria-labelledby="modal-title" role="dialog" aria-modal="true">
          <div className="flex items-center justify-center min-h-screen px-4 pt-4 pb-20 text-center sm:block sm:p-0">
            <div className="fixed inset-0 bg-slate-900 bg-opacity-75 transition-opacity backdrop-blur-sm" onClick={closeModal}></div>

            <span className="hidden sm:inline-block sm:align-middle sm:h-screen" aria-hidden="true">&#8203;</span>

            <div className="inline-block align-bottom bg-white rounded-xl text-left overflow-hidden shadow-2xl transform transition-all sm:my-8 sm:align-middle sm:max-w-4xl w-full">
              <div className="bg-white px-6 pt-6 pb-6">
                <div className="flex justify-between items-center mb-6 border-b pb-4">
                  <h3 className="text-xl font-bold text-slate-800" id="modal-title">
                    {editingId ? '編輯資料' : '新增資料'}
                  </h3>
                  <button onClick={closeModal} className="text-slate-400 hover:text-slate-600 transition-colors bg-slate-100 p-1 rounded-full">
                    <X className="h-5 w-5" />
                  </button>
                </div>
                
                <div className="grid grid-cols-1 lg:grid-cols-2 gap-8">
                  {/* Left Column: Basic Info */}
                  <div className="space-y-5">
                      <div className="flex gap-4">
                          <div className="w-1/3">
                            <label className="block text-sm font-bold text-slate-700 mb-1">ID (流水號)</label>
                            <input 
                                type="text" 
                                className="block w-full border border-slate-300 bg-slate-50 rounded-md py-2 px-3 text-sm font-mono"
                                value={formData.id}
                                onChange={(e) => setFormData({...formData, id: e.target.value})}
                            />
                          </div>
                          <div className="w-2/3">
                             <label className="block text-sm font-bold text-slate-700 mb-1">組織單位</label>
                             <input 
                                type="text" 
                                className="block w-full border border-slate-300 rounded-md shadow-sm py-2 px-3 focus:ring-blue-500 focus:border-blue-500 sm:text-sm"
                                value={formData.organization}
                                onChange={(e) => setFormData({...formData, organization: e.target.value})}
                                placeholder="例：環境部、工研院"
                            />
                          </div>
                      </div>

                      <div>
                          <label className="block text-sm font-bold text-slate-700 mb-1">姓名 / 職稱 (Name/Role)</label>
                          <input 
                            type="text" 
                            className="block w-full border border-slate-300 rounded-md shadow-sm py-2 px-3 focus:ring-blue-500 focus:border-blue-500 sm:text-sm"
                            value={formData.name}
                            onChange={(e) => setFormData({...formData, name: e.target.value})}
                            placeholder="例：環資長官(業主)"
                          />
                      </div>

                      <div className="bg-slate-50 p-4 rounded-lg border border-slate-200">
                          <h4 className="text-xs font-bold text-slate-500 uppercase mb-3">參與狀態評估 (C → D)</h4>
                          <div className="grid grid-cols-2 gap-4">
                            <div>
                                <label className="block text-xs font-semibold text-slate-600 mb-1">目前狀態 (Current)</label>
                                <select 
                                    className="block w-full py-2 px-3 border border-gray-300 bg-white rounded shadow-sm focus:ring-blue-500 focus:border-blue-500 sm:text-sm"
                                    value={formData.currentStatus}
                                    onChange={(e) => setFormData({...formData, currentStatus: e.target.value})}
                                >
                                    {STATUS_LEVELS.map(lvl => (
                                    <option key={lvl.value} value={lvl.value}>{lvl.label}</option>
                                    ))}
                                </select>
                            </div>
                            <div>
                                <label className="block text-xs font-semibold text-slate-600 mb-1">希望狀態 (Desired)</label>
                                <select 
                                    className="block w-full py-2 px-3 border border-gray-300 bg-white rounded shadow-sm focus:ring-blue-500 focus:border-blue-500 sm:text-sm"
                                    value={formData.desiredStatus}
                                    onChange={(e) => setFormData({...formData, desiredStatus: e.target.value})}
                                >
                                    {STATUS_LEVELS.map(lvl => (
                                    <option key={lvl.value} value={lvl.value}>{lvl.label}</option>
                                    ))}
                                </select>
                            </div>
                          </div>
                      </div>
                      
                      {/* 新增：公司影響力選擇區塊 */}
                      <div className="bg-blue-50 p-4 rounded-lg border border-blue-100">
                           <h4 className="text-xs font-bold text-blue-600 uppercase mb-3 flex items-center">
                               <Target className="w-3 h-3 mr-1" />
                               本公司對其影響力 (Influence)
                           </h4>
                           <div>
                                <select 
                                    className="block w-full py-2 px-3 border border-blue-200 bg-white rounded shadow-sm focus:ring-blue-500 focus:border-blue-500 sm:text-sm"
                                    value={formData.influenceLevel}
                                    onChange={(e) => setFormData({...formData, influenceLevel: e.target.value})}
                                >
                                    {INFLUENCE_LEVELS.map(lvl => (
                                    <option key={lvl.value} value={lvl.value}>{lvl.label}</option>
                                    ))}
                                </select>
                                <p className="text-[10px] text-blue-400 mt-1">
                                    * 評估我們對於該利害關係人的決策或態度，具有多大的影響能力。
                                </p>
                           </div>
                      </div>

                      <label className="flex items-center p-3 border border-indigo-100 bg-indigo-50 rounded-lg cursor-pointer hover:bg-indigo-100 transition-colors">
                            <input 
                            type="checkbox" 
                            className="h-4 w-4 text-indigo-600 focus:ring-indigo-500 border-gray-300 rounded"
                            checked={formData.isKeyRole}
                            onChange={(e) => setFormData({...formData, isKeyRole: e.target.checked})}
                            />
                            <span className="ml-2 block text-sm font-bold text-indigo-900">
                            標記為關鍵角色 (Key Role) - 風險判斷依據
                            </span>
                      </label>
                  </div>

                  {/* Right Column: Details */}
                  <div className="space-y-4">
                      <div>
                        <label className="block text-sm font-bold text-slate-700 mb-1">關注點與痛點 (Interests & Pain Points)</label>
                        <textarea 
                          rows={3}
                          className="block w-full border border-slate-300 rounded-md shadow-sm py-2 px-3 focus:ring-blue-500 focus:border-blue-500 sm:text-sm"
                          value={formData.interests}
                          onChange={(e) => setFormData({...formData, interests: e.target.value})}
                          placeholder="● 痛點：...&#10;● 關注點：..."
                        />
                      </div>

                      <div>
                        <label className="block text-sm font-bold text-slate-700 mb-1">管理與行動策略 (Strategy & Action)</label>
                        <textarea 
                          rows={3}
                          className="block w-full border border-slate-300 rounded-md shadow-sm py-2 px-3 focus:ring-blue-500 focus:border-blue-500 sm:text-sm"
                          value={formData.strategy}
                          onChange={(e) => setFormData({...formData, strategy: e.target.value})}
                          placeholder="具體的管理方式或應對策略..."
                        />
                      </div>

                      <div className="grid grid-cols-2 gap-4">
                          <div className="col-span-2">
                             <label className="block text-sm font-bold text-slate-700 mb-1">溝通需求 (Needs)</label>
                             <input 
                                type="text" 
                                className="block w-full border border-slate-300 rounded-md shadow-sm py-2 px-3 focus:ring-blue-500 focus:border-blue-500 sm:text-sm"
                                value={formData.needs}
                                onChange={(e) => setFormData({...formData, needs: e.target.value})}
                                placeholder="例：成效報告、合規驗證"
                              />
                          </div>
                          <div>
                             <label className="block text-sm font-bold text-slate-700 mb-1">溝通管道/頻率</label>
                             <input 
                                type="text" 
                                className="block w-full border border-slate-300 rounded-md shadow-sm py-2 px-3 focus:ring-blue-500 focus:border-blue-500 sm:text-sm"
                                value={formData.frequency}
                                onChange={(e) => setFormData({...formData, frequency: e.target.value})}
                                placeholder="例：每週工作坊"
                              />
                          </div>
                          <div>
                             <label className="block text-sm font-bold text-slate-700 mb-1">詳細程度</label>
                             <input 
                                type="text" 
                                className="block w-full border border-slate-300 rounded-md shadow-sm py-2 px-3 focus:ring-blue-500 focus:border-blue-500 sm:text-sm"
                                value={formData.detailLevel}
                                onChange={(e) => setFormData({...formData, detailLevel: e.target.value})}
                                placeholder="例：高階摘要、技術細節"
                              />
                          </div>
                      </div>
                  </div>
                </div>

              </div>
              <div className="bg-gray-50 px-6 py-4 sm:flex sm:flex-row-reverse border-t border-gray-100">
                <button 
                  type="button" 
                  className="w-full inline-flex justify-center rounded-lg border border-transparent shadow-sm px-6 py-2 bg-blue-600 text-base font-medium text-white hover:bg-blue-700 focus:outline-none focus:ring-2 focus:ring-offset-2 focus:ring-blue-500 sm:ml-3 sm:w-auto sm:text-sm"
                  onClick={handleSave}
                >
                  <Save className="h-4 w-4 mr-2" />
                  儲存
                </button>
                <button 
                  type="button" 
                  className="mt-3 w-full inline-flex justify-center rounded-lg border border-gray-300 shadow-sm px-6 py-2 bg-white text-base font-medium text-slate-700 hover:bg-gray-50 focus:outline-none focus:ring-2 focus:ring-offset-2 focus:ring-blue-500 sm:mt-0 sm:ml-3 sm:w-auto sm:text-sm"
                  onClick={closeModal}
                >
                  取消
                </button>
              </div>
            </div>
          </div>
        </div>
      )}

      {/* Print Styles */}
      <style>{`
        @media print {
          @page { size: landscape; margin: 0.5cm; }
          .print\\:hidden { display: none !important; }
          .print\\:bg-white { background-color: white !important; }
          .print\\:shadow-none { box-shadow: none !important; }
          .print\\:ring-0 { box-shadow: none !important; }
          body { -webkit-print-color-adjust: exact; background: white; }
          table { width: 100% !important; font-size: 10pt; }
          th, td { padding: 6px 4px !important; border-bottom: 1px solid #ddd; }
        }
      `}</style>
    </div>
  );
}