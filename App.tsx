import React, { useState } from 'react';
import * as XLSX from 'xlsx';
import { 
  Document, Packer, Paragraph, TextRun, AlignmentType, 
  Table, TableRow, TableCell, WidthType
} from 'docx';
import FileSaver from 'file-saver';
import { 
  Upload, Search, Shield, ShieldAlert, ShieldCheck, UserCheck, 
  FileSpreadsheet, FileText, RefreshCw, Clock, 
  Grip, AlertCircle, Calendar, Settings2, BarChart3, ListFilter,
  ArrowRightCircle, ArrowRight
} from 'lucide-react';
import { AttendanceRecord, AnalysisResult, RuleConfig } from './types';
import { analyzeAttendance } from './utils/attendanceLogic';
import { isValid, format } from 'date-fns';

const App: React.FC = () => {
  const [loading, setLoading] = useState(false);
  const [data, setData] = useState<AnalysisResult | null>(null);
  const [error, setError] = useState<string | null>(null);
  const [searchTerm, setSearchTerm] = useState('');
  const [rules, setRules] = useState<RuleConfig>({
    morningStart: '07:00', morningEnd: '08:30',
    afternoonStart: '13:30', afternoonEnd: '14:30',
    whitelist: ['林圣', '潘铭辉', '陈旭东'] // 保持后台静默豁免
  });
  const [startDate, setStartDate] = useState('');
  const [endDate, setEndDate] = useState('');

  const handleFileUpload = (event: React.ChangeEvent<HTMLInputElement>) => {
    const file = event.target.files?.[0];
    if (!file) return;

    setLoading(true);
    setError(null);

    const reader = new FileReader();
    reader.onload = (e) => {
      try {
        const bstr = e.target?.result;
        const workbook = XLSX.read(bstr, { type: 'binary', cellDates: true });
        const worksheet = workbook.Sheets[workbook.SheetNames[0]];
        const rawData = XLSX.utils.sheet_to_json<any[]>(worksheet, { header: 1 });
        
        const records: AttendanceRecord[] = rawData.slice(1)
          .filter(row => row.length >= 3 && row[0]) 
          .map(row => ({
            name: String(row[0]).trim(),
            unit: String(row[1]).trim(),
            timestamp: row[2] instanceof Date ? row[2] : new Date(row[2]),
          }))
          .filter(r => !isNaN(r.timestamp.getTime()));

        if (records.length === 0) throw new Error("表格解析失败。请确保文件包含姓名、单位、打卡时间。");
        
        let customRange = undefined;
        if (startDate && endDate) {
          const s = new Date(startDate);
          const e = new Date(endDate);
          if (isValid(s) && isValid(e)) customRange = { start: s, end: e };
        }

        setData(analyzeAttendance(records, rules, customRange));
      } catch (err: any) {
        setError(err.message || "文件解析失败");
      } finally {
        setLoading(false);
      }
    };
    reader.readAsBinaryString(file);
  };

  const handleExportExcel = () => {
    if (!data) return;
    const detailWs = XLSX.utils.json_to_sheet(data.missedPunches.map(p => ({
      "姓名": p.name,
      "单位": p.unit,
      "异常日期": p.date,
      "核查时段": p.session,
      "判定状态": p.status,
      "流水实录": p.actualTime || "未打卡"
    })));
    const summaryWs = XLSX.utils.json_to_sheet(data.summary.unitRanking.map(u => ({
      "单位名称": u.unit,
      "累计异常频次": u.count,
      "周期": data.summary.processedMonth
    })));
    const wb = XLSX.utils.book_new();
    XLSX.utils.book_append_sheet(wb, summaryWs, "统计汇总");
    XLSX.utils.book_append_sheet(wb, detailWs, "人员明细");
    XLSX.writeFile(wb, `督察报表_${data.summary.processedMonth}.xlsx`);
  };

  const handleExportWord = async () => {
    if (!data) return;

    const totalIssues = data.summary.totalAbsences + data.summary.totalLates;
    const today = format(new Date(), 'yyyy年MM月dd日');
    const margin = 1587; 
    const lineSpacing = 600;
    const firstLineIndent = 640;

    const tableHeader = new TableRow({
      children: ['序号', '姓名', '单位', '日期', '异常'].map(h => 
        new TableCell({ 
          children: [new Paragraph({ 
            text: h, 
            alignment: AlignmentType.CENTER,
            spacing: { line: lineSpacing, lineRule: 'exact' }
          })], 
          shading: { fill: "F2F2F2" } 
        })
      )
    });

    const tableRows = data.missedPunches.map((p, i) => new TableRow({
      children: [
        new TableCell({ children: [new Paragraph({ text: `${i + 1}`, alignment: AlignmentType.CENTER, spacing: { line: lineSpacing, lineRule: 'exact' } })] }),
        new TableCell({ children: [new Paragraph({ text: p.name, alignment: AlignmentType.CENTER, spacing: { line: lineSpacing, lineRule: 'exact' } })] }),
        new TableCell({ children: [new Paragraph({ text: p.unit, alignment: AlignmentType.CENTER, spacing: { line: lineSpacing, lineRule: 'exact' } })] }),
        new TableCell({ children: [new Paragraph({ text: p.date, alignment: AlignmentType.CENTER, spacing: { line: lineSpacing, lineRule: 'exact' } })] }),
        new TableCell({ children: [new Paragraph({ text: p.status, alignment: AlignmentType.CENTER, spacing: { line: lineSpacing, lineRule: 'exact' } })] }),
      ]
    }));

    const doc = new Document({
      sections: [{
        properties: {
          page: {
            margin: { top: margin, bottom: margin, left: margin, right: margin }
          }
        },
        children: [
          new Paragraph({
            alignment: AlignmentType.CENTER,
            children: [
              new TextRun({ 
                text: "★ 内部勤务督察通报 ★", 
                bold: true, 
                color: "FF0000", 
                size: 44, 
                font: "方正小标宋简体" 
              })
            ],
            spacing: { after: 400, line: lineSpacing, lineRule: 'exact' }
          }),
          new Paragraph({
            alignment: AlignmentType.CENTER,
            children: [
              new TextRun({ text: `关于 ${data.summary.processedMonth} 期间勤务核查情况的通报`, bold: true, size: 32, font: "黑体" })
            ],
            spacing: { after: 600, line: lineSpacing, lineRule: 'exact' }
          }),
          new Paragraph({
            indent: { firstLine: firstLineIndent },
            children: [
              new TextRun({ 
                text: `为进一步严明纪律作风，督察组利用“舟舟考勤”系统对 ${data.summary.processedMonth} 期间的考勤情况进行了专项核查。现通报如下：`, 
                font: "仿宋_GB2312", 
                size: 32 
              }),
            ],
            spacing: { line: lineSpacing, lineRule: 'exact' }
          }),
          new Paragraph({
            indent: { firstLine: firstLineIndent },
            children: [new TextRun({ text: "一、 基本核查情况", font: "黑体", size: 32 })],
            spacing: { before: 400, after: 200, line: lineSpacing, lineRule: 'exact' }
          }),
          new Paragraph({
            indent: { firstLine: firstLineIndent },
            children: [
              new TextRun({ 
                text: `本次共核查人员 ${data.summary.totalEmployees} 人，累计核查出异常打卡记录 ${totalIssues} 条。其中，未打卡记录 ${data.summary.totalAbsences} 条，迟到记录 ${data.summary.totalLates} 条。`, 
                font: "仿宋_GB2312", 
                size: 32 
              }),
            ],
            spacing: { line: lineSpacing, lineRule: 'exact' }
          }),
          new Paragraph({
            indent: { firstLine: firstLineIndent },
            children: [new TextRun({ text: "二、 异常明细公示", font: "楷体_GB2312", size: 32, bold: true })],
            spacing: { before: 400, after: 200, line: lineSpacing, lineRule: 'exact' }
          }),
          new Table({
            width: { size: 100, type: WidthType.PERCENTAGE },
            rows: [tableHeader, ...tableRows],
          }),
          new Paragraph({
            indent: { firstLine: firstLineIndent },
            children: [new TextRun({ text: "三、 工作要求", font: "黑体", size: 32 })],
            spacing: { before: 400, after: 200, line: lineSpacing, lineRule: 'exact' }
          }),
          new Paragraph({
            indent: { firstLine: firstLineIndent },
            children: [
              new TextRun({ text: "（一）强化意识。各单位要高度重视，自觉遵守制度。\n（二）规范请假。因公外出需提前备案，严禁无故漏刷。\n（三）严肃追究。异常人员需在3日内提交说明。", font: "仿宋_GB2312", size: 32 }),
            ],
            spacing: { line: lineSpacing, lineRule: 'exact' }
          }),
          new Paragraph({
            alignment: AlignmentType.RIGHT,
            children: [new TextRun({ text: "\n\n督察办公室", bold: true, font: "仿宋_GB2312", size: 32 })],
            spacing: { line: lineSpacing, lineRule: 'exact' }
          }),
          new Paragraph({
            alignment: AlignmentType.RIGHT,
            children: [new TextRun({ text: today, font: "仿宋_GB2312", size: 32 })],
            spacing: { line: lineSpacing, lineRule: 'exact' }
          })
        ],
      }],
    });

    const blob = await Packer.toBlob(doc);
    FileSaver.saveAs(blob, `内部通报_${data.summary.processedMonth}.docx`);
  };

  const filtered = data?.missedPunches.filter(p => p.name.includes(searchTerm) || p.unit.includes(searchTerm)) || [];

  return (
    <div className="min-h-screen flex flex-col">
      <nav className="police-gradient text-white h-20 flex items-center px-10 shadow-2xl sticky top-0 z-50 shine-effect">
        <div className="flex items-center space-x-4">
          <Shield className="w-10 h-10 text-white/90 drop-shadow-[0_0_8px_rgba(255,255,255,0.5)]" />
          <div className="flex flex-col -space-y-1">
            <h1 className="text-2xl font-black italic tracking-tighter">舟舟考勤</h1>
            <span className="text-[10px] uppercase font-bold tracking-[0.4em] opacity-40">Professional Version 3.5</span>
          </div>
        </div>
        {data && (
          <div className="ml-auto flex items-center space-x-4">
            <button onClick={handleExportWord} className="group bg-rose-600 text-white px-6 py-2.5 rounded-2xl text-sm font-black shadow-lg flex items-center hover:bg-rose-700 hover:scale-105 active:scale-95 transition-all">
              <FileText className="w-4 h-4 mr-2" /> 导出公文 Word
            </button>
            <button onClick={handleExportExcel} className="group bg-blue-800 text-white px-6 py-2.5 rounded-2xl text-sm font-black shadow-lg flex items-center border border-white/20 hover:bg-blue-700 hover:scale-105 active:scale-95 transition-all">
              <FileSpreadsheet className="w-4 h-4 mr-2" /> 导出统计 Excel
            </button>
            <button onClick={() => window.location.reload()} className="p-2.5 bg-white/10 rounded-2xl border border-white/20 hover:bg-white/20">
              <RefreshCw className="w-5 h-5" />
            </button>
          </div>
        )}
      </nav>

      <main className="flex-1 max-w-7xl mx-auto w-full px-8 py-10">
        {!data && !loading && (
          <div className="max-w-4xl mx-auto space-y-10 animate-in fade-in slide-in-from-bottom-8 duration-700">
            <div className="bg-white rounded-[3.5rem] shadow-2xl overflow-hidden border border-gray-100">
              <div className="police-gradient p-12 text-white relative">
                <div className="absolute right-12 top-1/2 -translate-y-1/2 opacity-5 pointer-events-none">
                  <ShieldCheck className="w-64 h-64 rotate-12" />
                </div>
                <div className="relative z-10">
                  <div className="inline-block px-4 py-1.5 bg-white/10 backdrop-blur-md rounded-full border border-white/20 text-[10px] font-black uppercase tracking-[0.2em] mb-6">
                    Police Supervision Intelligence
                  </div>
                  <h2 className="text-4xl font-black mb-4 tracking-tight">警务勤务核查中枢</h2>
                  <p className="opacity-70 text-base font-medium leading-relaxed max-w-xl">
                    遵循《公安机关公文处理实施细则》标准排版，集成人员白名单豁免机制，一键实现从“原始流水”到“标准公文通报”的数字化跨越。
                  </p>
                </div>
              </div>
              
              <div className="p-12 grid grid-cols-1 md:grid-cols-2 gap-10">
                <div className="space-y-8">
                  <div className="bg-gray-50/80 p-8 rounded-[2.5rem] border border-gray-100 space-y-6">
                    <div className="flex items-center space-x-3 text-blue-900 font-black uppercase tracking-widest text-xs">
                      <Settings2 className="w-5 h-5" /> <span>核查阈值管理 (判定打卡区间)</span>
                    </div>
                    
                    <div className="space-y-4">
                      {/* 上午时间段 */}
                      <div className="space-y-2">
                        <label className="text-[10px] font-black text-gray-400 ml-1 uppercase tracking-widest">上午核查时段</label>
                        <div className="flex items-center space-x-3">
                          <input type="time" value={rules.morningStart} onChange={e => setRules({...rules, morningStart: e.target.value})} className="flex-1 p-3.5 rounded-2xl border-2 border-transparent bg-white font-bold shadow-sm focus:border-blue-500 outline-none text-sm" />
                          <ArrowRight className="w-4 h-4 text-gray-300" />
                          <input type="time" value={rules.morningEnd} onChange={e => setRules({...rules, morningEnd: e.target.value})} className="flex-1 p-3.5 rounded-2xl border-2 border-transparent bg-white font-bold shadow-sm focus:border-blue-500 outline-none text-sm" />
                        </div>
                      </div>

                      {/* 下午时间段 */}
                      <div className="space-y-2">
                        <label className="text-[10px] font-black text-gray-400 ml-1 uppercase tracking-widest">下午核查时段</label>
                        <div className="flex items-center space-x-3">
                          <input type="time" value={rules.afternoonStart} onChange={e => setRules({...rules, afternoonStart: e.target.value})} className="flex-1 p-3.5 rounded-2xl border-2 border-transparent bg-white font-bold shadow-sm focus:border-blue-500 outline-none text-sm" />
                          <ArrowRight className="w-4 h-4 text-gray-300" />
                          <input type="time" value={rules.afternoonEnd} onChange={e => setRules({...rules, afternoonEnd: e.target.value})} className="flex-1 p-3.5 rounded-2xl border-2 border-transparent bg-white font-bold shadow-sm focus:border-blue-500 outline-none text-sm" />
                        </div>
                      </div>
                    </div>
                    
                    <div className="pt-4 border-t border-gray-200">
                       <div className="flex items-center space-x-2 text-blue-900 font-black uppercase tracking-widest text-xs mb-4">
                        <Calendar className="w-5 h-5" /> <span>指定核查日期区间</span>
                      </div>
                      <div className="grid grid-cols-2 gap-4">
                        <div className="space-y-1.5">
                          <label className="text-[9px] font-bold text-gray-400 ml-1">开始日期</label>
                          <input type="date" value={startDate} onChange={e => setStartDate(e.target.value)} className="w-full p-3 rounded-xl border-2 border-transparent bg-white font-bold text-xs shadow-sm" />
                        </div>
                        <div className="space-y-1.5">
                          <label className="text-[9px] font-bold text-gray-400 ml-1">结束日期</label>
                          <input type="date" value={endDate} onChange={e => setEndDate(e.target.value)} className="w-full p-3 rounded-xl border-2 border-transparent bg-white font-bold text-xs shadow-sm" />
                        </div>
                      </div>
                    </div>
                  </div>
                </div>

                <label className="flex flex-col items-center justify-center border-4 border-dashed rounded-[3rem] border-blue-100 cursor-pointer hover:border-blue-600 hover:bg-blue-50/50 transition-all group relative overflow-hidden bg-gray-50/30">
                  <div className="absolute inset-0 bg-gradient-to-br from-blue-500/5 to-transparent opacity-0 group-hover:opacity-100 transition-opacity"></div>
                  <Upload className="w-16 h-16 text-blue-900/20 group-hover:text-blue-600 mb-6 transition-all group-hover:scale-110" />
                  <span className="font-black text-xl text-gray-700 group-hover:text-blue-950">上传勤务流水表格</span>
                  <p className="text-xs text-gray-400 mt-3 font-bold uppercase tracking-widest">请确保表格包含：姓名、单位、打卡时间</p>
                  <input type="file" className="hidden" accept=".xlsx,.xls" onChange={handleFileUpload} />
                </label>
              </div>
            </div>
            
            {error && (
              <div className="p-6 bg-rose-50 text-rose-600 rounded-3xl font-black flex items-center justify-center border border-rose-100 shadow-xl animate-bounce">
                <AlertCircle className="w-6 h-6 mr-3" /> {error}
              </div>
            )}
          </div>
        )}

        {loading && (
          <div className="flex flex-col items-center justify-center py-48">
            <div className="relative w-40 h-40">
              <div className="absolute inset-0 rounded-full border-b-4 border-blue-900 animate-spin"></div>
              <div className="absolute inset-4 rounded-full border-t-4 border-blue-400 animate-spin-slow"></div>
              <Shield className="absolute inset-0 m-auto w-12 h-12 text-blue-900 opacity-20" />
            </div>
            <h3 className="text-3xl font-black text-blue-950 mt-12 tracking-[0.4em] uppercase animate-pulse">正在进行大数据比对...</h3>
          </div>
        )}

        {data && (
          <div className="space-y-12 animate-in fade-in slide-in-from-bottom-10 duration-700">
            <div className="grid grid-cols-1 md:grid-cols-2 lg:grid-cols-4 gap-8">
              {[
                { label: '核查周期', value: data.summary.processedMonth, icon: Clock, color: 'text-blue-600', bg: 'bg-blue-50' },
                { label: '核查人数', value: `${data.summary.totalEmployees} 人`, icon: UserCheck, color: 'text-emerald-600', bg: 'bg-emerald-50' },
                { label: '异常占比', value: `${Math.round(((data.summary.totalAbsences + data.summary.totalLates) / (data.summary.totalEmployees * 2 * 20 || 1)) * 1000) / 10}%`, icon: ShieldCheck, color: 'text-indigo-600', bg: 'bg-indigo-50' },
                { label: '累计异常', value: `${data.summary.totalAbsences + data.summary.totalLates} 条`, icon: ShieldAlert, color: 'text-rose-600', bg: 'bg-rose-50' }
              ].map((stat, i) => (
                <div key={i} className="bg-white p-8 rounded-[2.5rem] shadow-xl border border-gray-100 flex flex-col items-center text-center group hover:bg-blue-950 transition-all duration-500">
                   <div className={`${stat.bg} w-16 h-16 rounded-2xl flex items-center justify-center mb-6 group-hover:scale-110 group-hover:rotate-6 transition-all`}>
                    <stat.icon className={`${stat.color} w-8 h-8`} />
                  </div>
                  <p className="text-[10px] font-black text-gray-400 uppercase tracking-widest mb-2 group-hover:text-blue-300 transition-colors">{stat.label}</p>
                  <p className="text-2xl font-black text-gray-900 group-hover:text-white transition-colors">{stat.value}</p>
                </div>
              ))}
            </div>

            <div className="grid grid-cols-1 lg:grid-cols-3 gap-10">
              <div className="lg:col-span-2 bg-white rounded-[3.5rem] shadow-2xl p-12 border border-gray-100 overflow-hidden relative">
                <div className="flex items-center justify-between mb-10">
                  <div className="flex items-center space-x-4">
                    <BarChart3 className="text-blue-900 w-8 h-8" />
                    <h3 className="text-2xl font-black text-blue-950 tracking-tight">单位异常分布预警 (Top 5)</h3>
                  </div>
                  <span className="px-4 py-1.5 bg-gray-100 rounded-full text-[10px] font-black text-gray-400">实时热度分析</span>
                </div>
                <div className="space-y-8">
                  {data.summary.unitRanking.slice(0, 5).map((u, i) => (
                    <div key={i} className="space-y-3 group cursor-default">
                      <div className="flex justify-between items-end">
                        <div className="flex items-center space-x-3">
                          <span className="text-lg font-black text-blue-900/20 group-hover:text-blue-900 transition-colors">0{i+1}</span>
                          <span className="font-black text-gray-700 tracking-tight">{u.unit}</span>
                        </div>
                        <span className="text-sm font-black text-rose-500">{u.count} 次异常</span>
                      </div>
                      <div className="h-4 bg-gray-50 rounded-full overflow-hidden shadow-inner">
                        <div 
                          className="h-full bg-gradient-to-r from-blue-700 to-blue-950 transition-all duration-1000 ease-out"
                          style={{ width: `${Math.min(100, (u.count / (Math.max(...data.summary.unitRanking.map(x => x.count)) || 1)) * 100)}%` }}
                        ></div>
                      </div>
                    </div>
                  ))}
                </div>
              </div>

              <div className="bg-white rounded-[3.5rem] shadow-2xl p-12 border border-gray-100 flex flex-col items-center justify-center text-center space-y-8">
                <div className="relative group">
                  <div className="w-40 h-40 rounded-full border-[16px] border-emerald-50 border-t-rose-500 animate-slow-spin shadow-[inset_0_0_20px_rgba(0,0,0,0.05)]"></div>
                  <div className="absolute inset-0 flex flex-col items-center justify-center">
                    <ShieldAlert className="w-10 h-10 text-rose-500 mb-1" />
                    <span className="text-3xl font-black text-rose-600">{Math.round((data.summary.totalAbsences / ((data.summary.totalAbsences + data.summary.totalLates) || 1)) * 100)}%</span>
                  </div>
                </div>
                <div className="space-y-3">
                  <h4 className="text-xl font-black text-gray-800 uppercase tracking-tight">异常行为倾向诊断</h4>
                  <p className="text-sm text-gray-400 font-bold leading-relaxed px-2">
                    {data.summary.totalAbsences > data.summary.totalLates 
                      ? "当前核查周期内，“未打卡”行为占主导地位，可能存在系统性考勤疏漏，建议加强教育培训。" 
                      : "当前周期内，“迟到”现象频发，建议各级指挥员加强早起岗、晚点名纪律整顿。"}
                  </p>
                </div>
              </div>
            </div>

            <div className="bg-white rounded-[3.5rem] shadow-2xl overflow-hidden border border-gray-100">
               <div className="p-10 bg-blue-950 text-white flex items-center justify-between">
                  <div className="flex items-center space-x-5">
                    <div className="p-3 bg-white/10 rounded-2xl">
                       <ListFilter className="w-6 h-6 text-blue-400" />
                    </div>
                    <div>
                      <h3 className="text-xl font-black tracking-tighter uppercase">单位量化督察明细表</h3>
                      <p className="text-[10px] font-bold text-blue-400/60 tracking-[0.3em] mt-1">Excel Data Summary Overview</p>
                    </div>
                  </div>
                  <button onClick={handleExportExcel} className="flex items-center space-x-2 text-[10px] font-black uppercase tracking-widest bg-white/10 hover:bg-white/20 px-4 py-2 rounded-xl transition-all">
                    <ArrowRightCircle className="w-4 h-4" /> <span>导出该统计</span>
                  </button>
               </div>
               <div className="overflow-x-auto">
                  <table className="w-full">
                    <thead>
                      <tr className="bg-gray-100/50 text-left text-[11px] font-black uppercase text-gray-400 tracking-[0.2em]">
                        <th className="px-12 py-6">单位名称</th>
                        <th className="px-12 py-6">总异常频次</th>
                        <th className="px-12 py-6">异常贡献度</th>
                        <th className="px-12 py-6 text-right">风险提示</th>
                      </tr>
                    </thead>
                    <tbody className="divide-y divide-gray-50">
                      {data.summary.unitRanking.map((u, idx) => (
                        <tr key={idx} className="hover:bg-blue-50/20 transition-colors">
                          <td className="px-12 py-7 font-black text-gray-700 text-lg">{u.unit}</td>
                          <td className="px-12 py-7 font-black text-rose-600 text-lg">{u.count} 次</td>
                          <td className="px-12 py-7">
                             <div className="flex items-center space-x-3">
                               <span className="font-bold text-gray-400 text-sm">
                                  {Math.round((u.count / ((data.summary.totalAbsences + data.summary.totalLates) || 1)) * 100)}%
                               </span>
                               <div className="w-24 h-1.5 bg-gray-100 rounded-full overflow-hidden">
                                  <div className="h-full bg-blue-500" style={{ width: `${(u.count / (Math.max(...data.summary.unitRanking.map(x => x.count)) || 1)) * 100}%` }}></div>
                               </div>
                             </div>
                          </td>
                          <td className="px-12 py-7 text-right">
                             <div className={`inline-flex items-center px-4 py-1 rounded-full text-[10px] font-black uppercase tracking-widest ${u.count > 10 ? 'bg-rose-100 text-rose-600 animate-pulse' : 'bg-emerald-100 text-emerald-600'}`}>
                                {u.count > 10 ? '高风险' : '可控范围'}
                             </div>
                          </td>
                        </tr>
                      ))}
                    </tbody>
                  </table>
               </div>
            </div>

            <div className="bg-white rounded-[3.5rem] shadow-2xl overflow-hidden border border-gray-100">
               <div className="p-10 bg-gray-50/50 border-b flex flex-col md:flex-row md:items-center gap-10">
                  <div className="flex items-center space-x-4">
                    <Grip className="text-blue-900 w-8 h-8 opacity-20" />
                    <h3 className="text-2xl font-black text-blue-950 tracking-tight">异常人员全口径核查库</h3>
                  </div>
                  <div className="md:ml-auto relative w-full md:w-96">
                    <Search className="absolute left-6 top-1/2 -translate-y-1/2 text-gray-300 w-5 h-5" />
                    <input 
                      type="text" 
                      placeholder="快速检索姓名、单位或日期..." 
                      value={searchTerm} 
                      onChange={e => setSearchTerm(e.target.value)} 
                      className="w-full pl-16 pr-8 py-4 rounded-[1.5rem] border-2 border-transparent bg-white text-base font-bold shadow-xl outline-none focus:border-blue-500 transition-all placeholder:text-gray-300" 
                    />
                  </div>
               </div>

               <div className="overflow-x-auto">
                  <table className="w-full">
                    <thead>
                      <tr className="bg-gray-100/30 text-left text-[11px] font-black uppercase text-gray-400 tracking-[0.3em]">
                        <th className="px-12 py-7">人员 / 日期</th>
                        <th className="px-12 py-7">所属单位</th>
                        <th className="px-12 py-7">时段</th>
                        <th className="px-12 py-7">督察结论</th>
                        <th className="px-12 py-7">证据存根</th>
                      </tr>
                    </thead>
                    <tbody className="divide-y divide-gray-50">
                      {filtered.map((item, idx) => (
                        <tr key={idx} className="hover:bg-blue-50/50 transition-colors group">
                          <td className="px-12 py-10">
                            <p className="font-black text-blue-950 text-xl group-hover:text-blue-700 transition-colors">{item.name}</p>
                            <p className="text-[10px] text-gray-400 font-mono font-black mt-1.5 uppercase tracking-widest">{item.date}</p>
                          </td>
                          <td className="px-12 py-10 text-sm font-black text-gray-600 uppercase tracking-[0.2em]">{item.unit}</td>
                          <td className="px-12 py-10">
                            <span className="text-[11px] font-black px-5 py-2.5 bg-gray-100 rounded-2xl text-gray-500 border border-gray-200">
                              {item.session} ({item.startTime}-{item.deadline})
                            </span>
                          </td>
                          <td className="px-12 py-10">
                            <span className={`text-[11px] font-black px-6 py-2.5 rounded-[1.2rem] border-2 ${
                              item.status === '未打卡' 
                              ? 'bg-rose-50 text-rose-600 border-rose-100' 
                              : 'bg-orange-50 text-orange-600 border-orange-100'
                            }`}>
                              {item.status}
                            </span>
                          </td>
                          <td className="px-12 py-10 text-sm font-bold text-gray-400 italic font-serif">
                            {item.actualTime ? `流水存证: ${item.actualTime}` : '暂无规定时段内流水'}
                          </td>
                        </tr>
                      ))}
                    </tbody>
                  </table>
               </div>
               
               <div className="p-16 bg-gray-50/50 text-center border-t border-gray-100">
                  <button onClick={() => setData(null)} className="group text-blue-950 font-black text-sm flex items-center mx-auto hover:scale-105 transition-all active:scale-95 px-8 py-4 bg-white rounded-full shadow-lg border border-gray-100">
                    <RefreshCw className="w-5 h-5 mr-3 group-hover:rotate-180 transition-transform duration-700" /> 重启勤务核查中枢
                  </button>
               </div>
            </div>
          </div>
        )}
      </main>

      <footer className="py-20 text-center bg-white border-t border-gray-100">
        <div className="flex flex-col items-center space-y-6 opacity-30 grayscale hover:grayscale-0 transition-all duration-700">
          <Shield className="w-12 h-12 text-blue-950" />
          <div className="text-[11px] font-black uppercase tracking-[0.5em] text-blue-950">
            舟舟智慧警备通 · 勤务督察核查系统
          </div>
          <p className="text-[10px] font-black text-gray-400 uppercase tracking-[0.3em] leading-loose">
            Digitized Security Supervision Platform<br/>
            © 2024 Command Center of Public Security Bureau · 技术支持
          </p>
        </div>
      </footer>
    </div>
  );
};

export default App;