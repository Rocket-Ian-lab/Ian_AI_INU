import React, { useState, useMemo, useRef } from 'react';
import { 
  BarChart, Bar, XAxis, YAxis, CartesianGrid, Tooltip, Legend, ResponsiveContainer, 
  LineChart, Line 
} from 'recharts';
import { 
  LayoutDashboard, 
  FileText, 
  Calculator, 
  ArrowRightLeft, 
  TrendingUp, 
  ChevronRight,
  Info,
  DollarSign,
  Package,
  Clock,
  ExternalLink,
  ShieldAlert,
  Truck,
  Zap,
  Download,
  RotateCw,
  FileCode
} from 'lucide-react';
import { motion, AnimatePresence } from 'motion/react';
import Markdown from 'react-markdown';
import remarkGfm from 'remark-gfm';
import jsPDF from 'jspdf';
import html2canvas from 'html2canvas';
import { Document, Packer, Paragraph, TextRun, HeadingLevel, Table, TableRow, TableCell, AlignmentType, WidthType, BorderStyle, ShadingType } from 'docx';
import { saveAs } from 'file-saver';
import { REPORT_CONTENT, COMPETITOR_DATA, COLLABORATION_CONTENT, COLLABORATION_SIMULATION_DATA } from './constants';
import { FinancialData, SCMIndicators } from './types';

// Initial Mock Data (2022-2024 Estimates for Celltrion)
const INITIAL_FINANCIALS: FinancialData[] = [
  {
    year: '2022',
    revenue: 22840,
    cogs: 10950,
    inventory: 24700,
    accountsReceivable: 8500,
    accountsPayable: 3800,
    netIncome: 5379,
    totalAssets: 97800,
    sgae: 5210,
  },
  {
    year: '2023',
    revenue: 21764,
    cogs: 10649,
    inventory: 23510,
    accountsReceivable: 9820,
    accountsPayable: 4210,
    netIncome: 5410,
    totalAssets: 99514,
    sgae: 4600,
  },
  {
    year: '2024',
    revenue: 34511, 
    cogs: 21450,
    inventory: 26420,
    accountsReceivable: 12500,
    accountsPayable: 6100,
    netIncome: 7520,
    totalAssets: 155000,
    sgae: 6540,
  }
];

export default function App() {
  const [activeTab, setActiveTab] = useState<'summary' | 'report' | 'calculator' | 'competitor' | 'collaboration'>('summary');
  const [financials, setFinancials] = useState<FinancialData[]>(INITIAL_FINANCIALS);
  const [isExporting, setIsExporting] = useState(false);
  const reportRef = useRef<HTMLDivElement>(null);
  const synergyRef = useRef<HTMLDivElement>(null);
  const fullReportRef = useRef<HTMLDivElement>(null);

  const handleDownloadFullPDF = async () => {
    if (!fullReportRef.current) return;
    setIsExporting(true);
    try {
      const parent = fullReportRef.current;
      const pages = Array.from(parent.querySelectorAll('.pdf-page'));
      const pdf = new jsPDF('p', 'mm', 'a4');
      const pdfWidth = pdf.internal.pageSize.getWidth();

      for (let i = 0; i < pages.length; i++) {
        const pageElement = pages[i] as HTMLElement;
        const canvas = await html2canvas(pageElement, {
          scale: 3,
          useCORS: true,
          logging: false,
          backgroundColor: '#ffffff',
          width: pageElement.offsetWidth,
          height: pageElement.offsetHeight,
          onclone: (clonedDoc) => {
            // Clean up elements
            const elements = clonedDoc.getElementsByTagName('*');
            for (let i = 0; i < elements.length; i++) {
              const el = elements[i] as HTMLElement;
              const styles = ['color', 'backgroundColor', 'borderColor', 'outlineColor', 'textDecorationColor', 'fill', 'stroke'];
              styles.forEach(prop => {
                const val = (el.style as any)[prop];
                if (val && (val.includes('oklab') || val.includes('oklch'))) {
                  (el.style as any)[prop] = '';
                }
              });
            }
            // Clean up style tags
            const styleTags = clonedDoc.getElementsByTagName('style');
            for (let i = 0; i < styleTags.length; i++) {
              styleTags[i].innerHTML = styleTags[i].innerHTML.replace(/(oklch|oklab)\s*\([^)]*\)/g, '#ccc');
            }
          }
        });

        const imgData = canvas.toDataURL('image/jpeg', 1.0);
        if (i > 0) pdf.addPage();
        
        const imgProps = pdf.getImageProperties(imgData);
        const imgHeightInMm = (imgProps.height * pdfWidth) / imgProps.width;
        
        pdf.addImage(imgData, 'JPEG', 0, 0, pdfWidth, imgHeightInMm);
      }

      pdf.save(`Celltrion_Full_Report_${new Date().toISOString().split('T')[0]}.pdf`);
    } catch (error) {
      console.error('PDF Generation Error:', error);
    } finally {
      setIsExporting(false);
    }
  };

  const handleDownloadWord = async () => {
    setIsExporting(true);
    try {
      const doc = new Document({
        sections: [{
          properties: {},
          children: [
            new Paragraph({
              text: "Celltrion SCM Strategic Report",
              heading: HeadingLevel.TITLE,
              alignment: AlignmentType.CENTER,
            }),
            new Paragraph({
              text: "Combined Strategic Fits & Financial Simulation Review",
              alignment: AlignmentType.CENTER,
              spacing: { after: 400 },
            }),
            new Paragraph({
              text: `Report Date: ${new Date().toLocaleDateString()}`,
              alignment: AlignmentType.RIGHT,
              spacing: { after: 1000 },
            }),

            // Strategic Findings
            new Paragraph({ text: "01. Strategic Findings", heading: HeadingLevel.HEADING_1, spacing: { before: 400, after: 200 } }),
            ...REPORT_CONTENT.split('\n').map(line => {
              if (line.startsWith('###')) {
                return new Paragraph({ text: line.replace(/###\s*/, ''), heading: HeadingLevel.HEADING_3, spacing: { before: 200, after: 100 } });
              }
              if (line.trim() === '') return new Paragraph({ text: "" });
              return new Paragraph({
                children: [new TextRun({ text: line.replace(/\*\*/g, ''), size: 24 })],
                spacing: { after: 120 }
              });
            }),

            // Synergy Innovation
            new Paragraph({ text: "02. Synergy Innovation", heading: HeadingLevel.HEADING_1, spacing: { before: 600, after: 200 } }),
            ...COLLABORATION_CONTENT.split('\n').map(line => {
              if (line.startsWith('###')) {
                return new Paragraph({ text: line.replace(/###\s*/, ''), heading: HeadingLevel.HEADING_3, spacing: { before: 200, after: 100 } });
              }
              return new Paragraph({ text: line.replace(/\*\*/g, ''), spacing: { after: 120 } });
            }),

            // Simulation Data Table
            new Paragraph({ text: "Simulation Projections", heading: HeadingLevel.HEADING_2, spacing: { before: 400, after: 200 } }),
            new Table({
              width: { size: 100, type: WidthType.PERCENTAGE },
              rows: [
                new TableRow({
                  children: [
                    new TableCell({ children: [new Paragraph({ children: [new TextRun({ text: "Metric", bold: true })] })], shading: { fill: "f1f5f9" } }),
                    new TableCell({ children: [new Paragraph({ children: [new TextRun({ text: "Before", bold: true })] })], shading: { fill: "f1f5f9" } }),
                    new TableCell({ children: [new Paragraph({ children: [new TextRun({ text: "After", bold: true })] })], shading: { fill: "f1f5f9" } }),
                  ]
                }),
                ...COLLABORATION_SIMULATION_DATA.map(sim => new TableRow({
                  children: [
                    new TableCell({ children: [new Paragraph({ text: sim.metric })] }),
                    new TableCell({ children: [new Paragraph({ text: `${sim.before}${sim.unit}` })] }),
                    new TableCell({ children: [new Paragraph({ text: `${sim.after}${sim.unit}` })] }),
                  ]
                }))
              ]
            }),

            // Benchmarks
            new Paragraph({ text: "03. Competitive Benchmarks", heading: HeadingLevel.HEADING_1, spacing: { before: 600, after: 200 } }),
            new Table({
              width: { size: 100, type: WidthType.PERCENTAGE },
              rows: [
                new TableRow({
                  children: [
                    new TableCell({ children: [new Paragraph({ children: [new TextRun({ text: "Feature", bold: true, color: "ffffff" })] })], shading: { fill: "1e293b", type: ShadingType.SOLID } }),
                    new TableCell({ children: [new Paragraph({ children: [new TextRun({ text: "Celltrion", bold: true, color: "ffffff" })] })], shading: { fill: "1e293b", type: ShadingType.SOLID } }),
                    new TableCell({ children: [new Paragraph({ children: [new TextRun({ text: "Samsung Bio", bold: true, color: "ffffff" })] })], shading: { fill: "1e293b", type: ShadingType.SOLID } }),
                  ]
                }),
                ...COMPETITOR_DATA.map(item => new TableRow({
                  children: [
                    new TableCell({ children: [new Paragraph({ children: [new TextRun({ text: item.feature, bold: true })] })], shading: { fill: "f8fafc" } }),
                    new TableCell({ children: [new Paragraph({ text: item.celltrion })] }),
                    new TableCell({ children: [new Paragraph({ text: item.samsungBio })] }),
                  ]
                }))
              ]
            }),
            
            new Paragraph({
              text: "\n(C) 2026 Celltrion Strategic Planning Group - Confidential Document",
              alignment: AlignmentType.CENTER,
              spacing: { before: 1000 }
            })
          ],
        }],
      });

      const blob = await Packer.toBlob(doc);
      saveAs(blob, `Celltrion_SCM_Report_${new Date().toISOString().split('T')[0]}.docx`);
    } catch (error) {
      console.error('Word Generation Error:', error);
    } finally {
      setIsExporting(false);
    }
  };

  const handleDownloadPDF = async (ref: React.RefObject<HTMLDivElement>, filename: string) => {
    if (!ref.current) return;
    setIsExporting(true);

    try {
      const element = ref.current;
      const canvas = await html2canvas(element, {
        scale: 2,
        useCORS: true,
        logging: false,
        backgroundColor: '#ffffff',
        windowWidth: element.scrollWidth,
        windowHeight: element.scrollHeight,
        onclone: (clonedDoc) => {
          // Clean up elements
          const elements = clonedDoc.getElementsByTagName('*');
          for (let i = 0; i < elements.length; i++) {
            const el = elements[i] as HTMLElement;
            const styles = ['color', 'backgroundColor', 'borderColor', 'outlineColor', 'textDecorationColor', 'fill', 'stroke'];
            styles.forEach(prop => {
              const val = (el.style as any)[prop];
              if (val && (val.includes('oklab') || val.includes('oklch'))) {
                (el.style as any)[prop] = '';
              }
            });
          }
          // Clean up style tags
          const styleTags = clonedDoc.getElementsByTagName('style');
          for (let i = 0; i < styleTags.length; i++) {
            styleTags[i].innerHTML = styleTags[i].innerHTML.replace(/(oklch|oklab)\s*\([^)]*\)/g, '#ccc');
          }
        }
      });

      const imgData = canvas.toDataURL('image/jpeg', 0.95);
      const pdf = new jsPDF('p', 'mm', 'a4');
      
      const pdfWidth = pdf.internal.pageSize.getWidth();
      const pdfHeight = pdf.internal.pageSize.getHeight();
      
      const imgProps = pdf.getImageProperties(imgData);
      const imgHeightInMm = (imgProps.height * pdfWidth) / imgProps.width;
      
      let heightLeft = imgHeightInMm;
      let position = 0;

      // First page
      pdf.addImage(imgData, 'JPEG', 0, position, pdfWidth, imgHeightInMm);
      heightLeft -= pdfHeight;

      // Subsequent pages if content is longer than one page
      while (heightLeft >= 0) {
        position = heightLeft - imgHeightInMm;
        pdf.addPage();
        pdf.addImage(imgData, 'JPEG', 0, position, pdfWidth, imgHeightInMm);
        heightLeft -= pdfHeight;
      }

      pdf.save(`${filename}_${new Date().toISOString().split('T')[0]}.pdf`);
    } catch (error) {
      console.error('PDF Generation Error:', error);
    } finally {
      setIsExporting(false);
    }
  };

  const indicators = useMemo(() => {
    return financials.map(d => {
      const doi = (d.inventory / d.cogs) * 365;
      const dso = (d.accountsReceivable / d.revenue) * 365;
      const dpo = (d.accountsPayable / d.cogs) * 365;
      const c2c = doi + dso - dpo;
      const assetTurnover = d.revenue / d.totalAssets;
      const roa = (d.netIncome / d.totalAssets) * 100;
      const cogsRatio = (d.cogs / d.revenue) * 100;
      const sgaeRatio = (d.sgae / d.revenue) * 100;

      return {
        year: d.year,
        doi: Number(doi.toFixed(1)),
        dso: Number(dso.toFixed(1)),
        dpo: Number(dpo.toFixed(1)),
        c2c: Number(c2c.toFixed(1)),
        assetTurnover: Number(assetTurnover.toFixed(2)),
        roa: Number(roa.toFixed(1)),
        cogsRatio: Number(cogsRatio.toFixed(1)),
        sgaeRatio: Number(sgaeRatio.toFixed(1)),
      };
    });
  }, [financials]);

  const latestIndicators = indicators[indicators.length - 1];

  return (
    <div className="min-h-screen bg-slate-50 flex flex-col font-sans border-8 border-slate-200">
      {/* Header - Professional Polish Style */}
      <header className="bg-slate-900 text-white px-8 py-6 flex flex-col md:flex-row items-center justify-between border-b-4 border-blue-600 sticky top-0 z-50 gap-4">
        <div>
          <h1 className="text-2xl font-bold tracking-tight uppercase leading-none">Celltrion SCM Strategy</h1>
          <p className="text-slate-400 text-[10px] mt-2 uppercase tracking-widest font-bold">Integrated Model Strategic Fit & Financial Impact</p>
        </div>
        <nav className="flex gap-1 bg-slate-800 p-1 rounded-sm">
          {[
            { id: 'summary', label: 'Summary', icon: LayoutDashboard },
            { id: 'report', label: 'Report', icon: FileText },
            { id: 'calculator', label: 'Financials', icon: Calculator },
            { id: 'competitor', label: 'Benchmarks', icon: ArrowRightLeft },
            { id: 'collaboration', label: 'Synergy', icon: Truck },
          ].map((tab) => (
            <button
              key={tab.id}
              onClick={() => setActiveTab(tab.id as any)}
              className={`flex items-center gap-2 px-4 py-2 rounded-sm text-[10px] font-black uppercase tracking-wider transition-all ${
                activeTab === tab.id 
                  ? 'bg-blue-600 text-white shadow-sm' 
                  : 'text-slate-400 hover:text-white hover:bg-slate-700'
              }`}
            >
              <tab.icon className="w-3.5 h-3.5" />
              {tab.label}
            </button>
          ))}
        </nav>

        <div className="flex gap-2">
          <button
            onClick={handleDownloadFullPDF}
            disabled={isExporting}
            className="flex items-center gap-2 bg-blue-600 text-white px-4 py-2 text-[10px] font-black uppercase tracking-widest hover:bg-blue-500 transition-all shadow-md active:scale-95 disabled:opacity-50"
          >
            {isExporting ? <RotateCw className="w-3.5 h-3.5 animate-spin" /> : <Download className="w-3.5 h-3.5" />}
            <span>PDF</span>
          </button>
          <button
            onClick={handleDownloadWord}
            disabled={isExporting}
            className="flex items-center gap-2 bg-slate-100 text-slate-800 px-4 py-2 text-[10px] font-black uppercase tracking-widest hover:bg-white transition-all shadow-md active:scale-95 disabled:opacity-50"
          >
            {isExporting ? <RotateCw className="w-3.5 h-3.5 animate-spin" /> : <FileCode className="w-3.5 h-3.5" />}
            <span>Word</span>
          </button>
        </div>
      </header>

      <main className="flex-1 p-8 max-w-7xl mx-auto w-full">
        <AnimatePresence mode="wait">
          {activeTab === 'summary' && (
            <motion.div
              key="summary"
              initial={{ opacity: 0, y: 10 }}
              animate={{ opacity: 1, y: 0 }}
              exit={{ opacity: 0, y: -10 }}
              className="space-y-8"
            >
              <div className="grid grid-cols-1 md:grid-cols-12 gap-8">
                {/* Left: Summary Content */}
                <section className="md:col-span-4 flex flex-col gap-6">
                  <div className="bg-white p-6 border border-slate-200 shadow-sm rounded-sm flex-1">
                    <h2 className="text-[11px] font-black text-blue-700 uppercase mb-4 border-b border-blue-50 pb-2 flex items-center gap-2 tracking-tighter">
                       <Info className="w-3 h-3" /> Executive Summary
                    </h2>
                    <p className="text-[13px] leading-relaxed text-slate-600">
                      셀트리온의 통합 모델(바이오시밀러·신약·CDMO)은 성장 잠재력을 확대하지만, 공급망 복잡성과 자원배분 갈등을 수반합니다. 
                      <span className="font-bold text-slate-900"> 핵심 과제는 사업부별 공급망 분리 설계(Selective Separation)</span>와 CDMO 전용 조직의 물리적·정보적 중립성 확보에 있습니다.
                    </p>
                    <div className="mt-6 grid grid-cols-1 gap-2 text-[10px]">
                      <div className="bg-slate-50 p-3 border-l-4 border-blue-600 font-bold uppercase tracking-tight">수익기반: 바이오시밀러 (Efficient)</div>
                      <div className="bg-slate-50 p-3 border-l-4 border-orange-500 font-bold uppercase tracking-tight">성장동력: CDMO (Hybrid)</div>
                      <div className="bg-slate-50 p-3 border-l-4 border-emerald-500 font-bold uppercase tracking-tight">혁신중심: 신약 (Responsive)</div>
                    </div>
                  </div>

                  <div className="bg-slate-900 border border-slate-800 p-6 rounded-sm text-white">
                    <h2 className="text-[9px] font-black text-blue-400 uppercase mb-4 tracking-[0.2em]">Strategic Directives</h2>
                    <ul className="text-[11px] space-y-4">
                      <li className="flex items-start gap-3">
                        <span className="w-5 h-5 rounded-full bg-blue-600 flex items-center justify-center shrink-0 text-[10px] font-bold">1</span>
                        <span className="leading-tight opacity-80">CDMO 전용 데이터 정보 방화벽 구축 및 기밀 유지 정책 명문화</span>
                      </li>
                      <li className="flex items-start gap-3">
                        <span className="w-5 h-5 rounded-full bg-blue-600 flex items-center justify-center shrink-0 text-[10px] font-bold">2</span>
                        <span className="leading-tight opacity-80">사업 특성별 재고 KPI(DOI) 및 가동률 타겟의 분리 운영 체계 도입</span>
                      </li>
                      <li className="flex items-start gap-3">
                        <span className="w-5 h-5 rounded-full bg-blue-600 flex items-center justify-center shrink-0 text-[10px] font-bold">3</span>
                        <span className="leading-tight opacity-80">글로벌 리스크 대응을 위한 듀얼 소싱 및 물류 거점 최적화</span>
                      </li>
                    </ul>
                  </div>
                </section>

                {/* Right: Charts & Metrics */}
                <div className="md:col-span-8 space-y-8">
                  {/* KPI Grid */}
                  <div className="bg-white p-6 border border-slate-200 shadow-sm rounded-sm">
                    <div className="flex justify-between items-center mb-6">
                      <h2 className="text-[11px] font-black text-blue-700 uppercase tracking-widest">Key SCM Financial Metrics (2024E)</h2>
                      <span className="text-[9px] bg-blue-50 text-blue-600 px-2 py-0.5 rounded-full font-black uppercase">Unit: Days / %</span>
                    </div>
                    <div className="grid grid-cols-2 lg:grid-cols-4 gap-4">
                      <MetricCard 
                        label="DOI (재고일수)" 
                        value={latestIndicators.doi} 
                        unit="일" 
                        accent="border-blue-500" 
                        trend="+4.2%" 
                        isUp={true} 
                      />
                      <MetricCard 
                        label="DSO (회전일수)" 
                        value={latestIndicators.dso} 
                        unit="일" 
                        accent="border-blue-500" 
                        trend="-1.5%" 
                        isUp={false} 
                      />
                      <MetricCard 
                        label="C2C Cycle" 
                        value={latestIndicators.c2c} 
                        unit="일" 
                        accent="border-emerald-500" 
                        trend="Total" 
                        isUp={true} 
                      />
                      <MetricCard 
                        label="ROA (수익성)" 
                        value={`${latestIndicators.roa}%`} 
                        unit="" 
                        accent="border-slate-800" 
                        trend="+0.8%" 
                        isUp={true} 
                      />
                    </div>
                    <div className="mt-6 p-4 bg-slate-50 text-slate-600 text-[11px] border border-slate-100 italic leading-relaxed">
                      <strong>Insight:</strong> DOI 상승은 선제적 투자의 결과이나, 매출 전환 속도가 뒤따르지 않을 경우 운전자본 부담으로 작용할 가능성이 높습니다.
                    </div>
                  </div>

                  {/* Chart Block */}
                  <div className="bg-white p-6 border border-slate-200 shadow-sm rounded-sm">
                    <h3 className="text-[11px] font-black mb-6 flex items-center gap-2 uppercase tracking-widest text-slate-800">
                      <TrendingUp className="w-3 h-3 text-blue-600" />
                      Supply Chain Efficiency Trends
                    </h3>
                    <div className="h-48">
                      <ResponsiveContainer width="100%" height="100%">
                        <LineChart data={indicators}>
                          <CartesianGrid strokeDasharray="3 3" vertical={false} stroke="#f1f5f9" />
                          <XAxis dataKey="year" fontSize={10} tick={{ fill: '#94a3b8', fontWeight: 'bold' }} axisLine={false} />
                          <YAxis fontSize={10} tick={{ fill: '#94a3b8', fontWeight: 'bold' }} axisLine={false} />
                          <Tooltip 
                            contentStyle={{ backgroundColor: '#fff', border: '1px solid #e2e8f0', borderRadius: '0px', fontSize: '10px', fontWeight: 'bold' }}
                          />
                          <Legend iconType="rect" wrapperStyle={{ fontSize: '9px', textTransform: 'uppercase', fontWeight: '900', paddingTop: '10px', letterSpacing: '0.1em' }} />
                          <Line type="step" dataKey="doi" name="DOI" stroke="#2563eb" strokeWidth={3} dot={{ r: 4, fill: '#2563eb' }} activeDot={{ r: 6 }} />
                          <Line type="step" dataKey="c2c" name="C2C" stroke="#059669" strokeWidth={3} dot={{ r: 4, fill: '#059669' }} activeDot={{ r: 6 }} />
                          <Line type="monotone" dataKey="roa" name="ROA" stroke="#f59e0b" strokeWidth={2} strokeDasharray="4 4" dot={false} />
                        </LineChart>
                      </ResponsiveContainer>
                    </div>
                  </div>

                  {/* Synergy Highlight Card */}
                  <div className="bg-blue-600 p-6 rounded-sm text-white shadow-lg overflow-hidden relative group">
                    <div className="absolute right-0 top-0 opacity-10 group-hover:scale-110 transition-transform pointer-events-none">
                      <Truck className="w-48 h-48 -mr-12 -mt-12" />
                    </div>
                    <div className="relative z-10">
                      <div className="flex justify-between items-start mb-6">
                        <div>
                          <h3 className="text-[11px] font-black mb-1 flex items-center gap-2 uppercase tracking-widest text-blue-100">
                            <Zap className="w-4 h-4 text-white" />
                            Coupang x Celltrion Strategic Synergy
                          </h3>
                          <p className="text-[18px] font-black tracking-tighter uppercase">SCM Innovation & Last-Mile Excellence</p>
                        </div>
                        <span className="bg-blue-500 text-[9px] font-black px-2 py-1 uppercase tracking-widest border border-blue-400">High Impact</span>
                      </div>
                      
                      <div className="grid grid-cols-1 md:grid-cols-2 gap-4">
                        <div className="bg-blue-700/40 p-4 border border-blue-400/30 hover:bg-blue-700/60 transition-colors">
                          <p className="text-[9px] font-black uppercase text-blue-200 mb-1 tracking-widest">Cold Chain Integration</p>
                          <p className="text-[12px] font-bold leading-tight">로켓프레시 저온망 연계 의약품 초신선 가시성 확보</p>
                        </div>
                        <div className="bg-blue-700/40 p-4 border border-blue-400/30 hover:bg-blue-700/60 transition-colors">
                          <p className="text-[9px] font-black uppercase text-blue-200 mb-1 tracking-widest">D2C Model Growth</p>
                          <p className="text-[12px] font-bold leading-tight">유통 단계 간소화 및 실시간 소비자 헬스케어 데이터 확보</p>
                        </div>
                      </div>
                      
                      <div className="mt-8 flex flex-col sm:flex-row items-center justify-between gap-4">
                        <p className="text-[10px] text-blue-200 font-medium italic">
                          "협업 시 재고 회전율 52% 개선 및 물류비 34% 절감 시뮬레이션 결과 도출"
                        </p>
                        <button 
                          onClick={() => setActiveTab('collaboration')}
                          className="flex items-center gap-2 bg-white text-blue-600 px-6 py-2.5 text-[10px] font-black uppercase tracking-widest hover:bg-blue-50 transition-all shadow-md active:scale-95 whitespace-nowrap"
                        >
                          View Full Synergy Strategy <ChevronRight className="w-3.5 h-3.5" />
                        </button>
                      </div>
                    </div>
                  </div>
                </div>
              </div>
            </motion.div>
          )}

          {activeTab === 'report' && (
            <motion.div
              key="report"
              initial={{ opacity: 0, x: 20 }}
              animate={{ opacity: 1, x: 0 }}
              exit={{ opacity: 0, x: -20 }}
              className="space-y-6"
            >
              <div className="flex justify-end gap-2">
                <button
                  onClick={() => handleDownloadPDF(reportRef, 'Celltrion_SCM_Strategy_Report')}
                  disabled={isExporting}
                  className="flex items-center gap-2 bg-slate-900 text-white px-6 py-3 text-[10px] font-black uppercase tracking-widest hover:bg-slate-800 transition-all shadow-md active:scale-95 disabled:opacity-50"
                >
                  {isExporting ? <RotateCw className="w-3.5 h-3.5 animate-spin" /> : <Download className="w-3.5 h-3.5" />}
                  <span>Export PDF</span>
                </button>
                <button
                  onClick={handleDownloadWord}
                  disabled={isExporting}
                  className="flex items-center gap-2 bg-white text-slate-900 border border-slate-200 px-6 py-3 text-[10px] font-black uppercase tracking-widest hover:bg-slate-50 transition-all shadow-md active:scale-95 disabled:opacity-50"
                >
                  {isExporting ? <RotateCw className="w-3.5 h-3.5 animate-spin" /> : <FileCode className="w-3.5 h-3.5" />}
                  <span>Export Word</span>
                </button>
              </div>

              <div 
                ref={reportRef}
                className="bg-white p-12 border border-slate-200 shadow-sm rounded-sm"
              >
                <div className="max-w-4xl mx-auto">
                <div className="flex flex-col md:flex-row justify-between items-start mb-10 pb-8 border-b-4 border-blue-600 gap-4">
                  <div>
                    <span className="text-[10px] font-black bg-slate-900 text-white px-2 py-1 rounded-sm uppercase tracking-[0.2em] mb-4 inline-block">Strategic Whitepaper</span>
                    <h2 className="text-3xl font-black text-slate-900 uppercase tracking-tighter leading-none">Strategic Fit Report</h2>
                    <p className="text-slate-400 mt-3 font-bold text-xs uppercase tracking-widest">Integrated Bio-Business Supply Chain Optimization</p>
                  </div>
                  <div className="text-right flex flex-col items-end gap-1">
                    <div className="text-[9px] text-slate-400 uppercase font-black tracking-widest">Confidentiality Tier</div>
                    <div className="text-[10px] font-black text-rose-600 border-2 border-rose-600 px-3 py-1 uppercase tracking-tighter shadow-[2px_2px_0px_0px_rgba(225,29,72,0.1)]">Strict Internal Only</div>
                  </div>
                </div>
                
                <div className="markdown-body">
                  <Markdown remarkPlugins={[remarkGfm]}>{REPORT_CONTENT}</Markdown>
                </div>

                <div className="mt-16 pt-8 border-t border-slate-100 flex justify-between items-center text-[10px] text-slate-400 uppercase tracking-widest font-black">
                  <span>Author: SCM Strategy Group</span>
                  <span>(C) 2026 Celltrion Strategic Planning</span>
                </div>
              </div>
            </div>
          </motion.div>
          )}

          {activeTab === 'calculator' && (
            <motion.div
              key="calculator"
              initial={{ opacity: 0, scale: 0.98 }}
              animate={{ opacity: 1, scale: 1 }}
              exit={{ opacity: 0, scale: 0.98 }}
              className="space-y-8"
            >
              <div className="bg-white border border-slate-200 shadow-sm rounded-sm overflow-hidden">
                <div className="p-6 border-b border-slate-100 flex justify-between items-center bg-slate-50">
                  <h3 className="text-[11px] font-black uppercase tracking-[0.2em] flex items-center gap-2">
                    <Calculator className="w-3.5 h-3.5 text-blue-600" />
                    Data Simulation Lab
                  </h3>
                  <p className="text-[10px] text-slate-400 font-bold uppercase tracking-widest">Live Dynamic Inputs</p>
                </div>
                
                <div className="overflow-x-auto">
                  <table className="w-full text-xs">
                    <thead className="bg-slate-900 text-white">
                      <tr>
                        <th className="p-4 text-left font-black uppercase tracking-widest text-[10px] border-r border-slate-800">FY</th>
                        <th className="p-4 text-left font-black uppercase tracking-widest text-[10px] border-r border-slate-800">Revenue (억)</th>
                        <th className="p-4 text-left font-black uppercase tracking-widest text-[10px] border-r border-slate-800">COGS (억)</th>
                        <th className="p-4 text-left font-black uppercase tracking-widest text-[10px] border-r border-slate-800">Inventory</th>
                        <th className="p-4 text-left font-black uppercase tracking-widest text-[10px] border-r border-slate-800">AR (Receivables)</th>
                        <th className="p-4 text-left font-black uppercase tracking-widest text-[10px] border-r border-slate-800">AP (Payables)</th>
                        <th className="p-4 text-left font-black uppercase tracking-widest text-[10px]">Net Income</th>
                      </tr>
                    </thead>
                    <tbody className="divide-y divide-slate-100 font-mono">
                      {financials.map((d, idx) => (
                        <tr key={idx} className="hover:bg-blue-50/30 transition-colors">
                          <td className="p-4 font-black text-slate-900 bg-slate-50 border-r border-slate-100">{d.year}</td>
                          <td className="p-2 border-r border-slate-100">
                            <input 
                              type="number" 
                              value={d.revenue} 
                              onChange={(e) => {
                                const newF = [...financials];
                                newF[idx].revenue = Number(e.target.value);
                                setFinancials(newF);
                              }}
                              className="w-full p-2 bg-transparent border-none focus:ring-2 focus:ring-blue-600 outline-none text-blue-700 font-bold text-right"
                            />
                          </td>
                          <td className="p-2 border-r border-slate-100">
                            <input 
                              type="number" 
                              value={d.cogs} 
                              onChange={(e) => {
                                const newF = [...financials];
                                newF[idx].cogs = Number(e.target.value);
                                setFinancials(newF);
                              }}
                              className="w-full p-2 bg-transparent border-none focus:ring-2 focus:ring-blue-600 outline-none text-right"
                            />
                          </td>
                          <td className="p-2 border-r border-slate-100">
                             <input 
                              type="number" 
                              value={d.inventory} 
                              onChange={(e) => {
                                const newF = [...financials];
                                newF[idx].inventory = Number(e.target.value);
                                setFinancials(newF);
                              }}
                              className="w-full p-2 bg-transparent border-none focus:ring-2 focus:ring-blue-600 outline-none text-right"
                            />
                          </td>
                          <td className="p-2 border-r border-slate-100">
                             <input 
                              type="number" 
                              value={d.accountsReceivable} 
                              onChange={(e) => {
                                const newF = [...financials];
                                newF[idx].accountsReceivable = Number(e.target.value);
                                setFinancials(newF);
                              }}
                              className="w-full p-2 bg-transparent border-none focus:ring-2 focus:ring-blue-600 outline-none text-right"
                            />
                          </td>
                           <td className="p-2 border-r border-slate-100">
                             <input 
                              type="number" 
                              value={d.accountsPayable} 
                              onChange={(e) => {
                                const newF = [...financials];
                                newF[idx].accountsPayable = Number(e.target.value);
                                setFinancials(newF);
                              }}
                              className="w-full p-2 bg-transparent border-none focus:ring-2 focus:ring-blue-600 outline-none text-right"
                            />
                          </td>
                          <td className="p-2">
                             <input 
                              type="number" 
                              value={d.netIncome} 
                              onChange={(e) => {
                                const newF = [...financials];
                                newF[idx].netIncome = Number(e.target.value);
                                setFinancials(newF);
                              }}
                              className="w-full p-2 bg-transparent border-none focus:ring-2 focus:ring-blue-600 outline-none text-emerald-600 font-bold text-right"
                            />
                          </td>
                        </tr>
                      ))}
                    </tbody>
                  </table>
                </div>
              </div>

              <div className="grid grid-cols-1 md:grid-cols-2 gap-8">

                <div className="bg-white p-6 border border-slate-200 shadow-sm rounded-sm">
                  <h4 className="text-[10px] font-black uppercase tracking-[0.2em] text-slate-400 mb-6 flex items-center gap-2">
                    <TrendingUp className="w-3 h-3 text-slate-400" /> Operational Trends over Time
                  </h4>
                  <div className="space-y-4">
                    {indicators.map((ind, i) => (
                      <div key={i} className="p-6 bg-slate-50 border-l-4 border-slate-900 group hover:border-blue-600 transition-all">
                        <div className="flex justify-between items-start mb-6">
                          <div>
                            <p className="text-[9px] font-black text-slate-400 uppercase tracking-tighter mb-1">{ind.year} Summary</p>
                            <div className="flex items-baseline gap-2">
                              <p className="text-3xl font-black text-slate-900 font-mono tracking-tighter">{ind.c2c}</p>
                              <p className="text-[10px] font-bold text-slate-500 uppercase tracking-widest">Days C2C</p>
                            </div>
                          </div>
                          <div className="text-right">
                            <p className="text-[9px] text-slate-400 font-black uppercase mb-1 tracking-widest">Efficiency Status</p>
                            <p className={`text-[11px] font-black px-2 py-1 uppercase tracking-tighter ${(ind.roa > 5 || ind.c2c < 600) ? 'bg-emerald-100 text-emerald-700' : 'bg-amber-100 text-amber-700'}`}>
                              {(ind.roa > 5 || ind.c2c < 600) ? 'Stable' : 'Risk Flag'}
                            </p>
                          </div>
                        </div>

                        <div className="grid grid-cols-2 sm:grid-cols-3 lg:grid-cols-6 gap-4 pt-4 border-t border-slate-200">
                          <div>
                            <p className="text-[8px] font-black text-slate-400 uppercase tracking-widest mb-1">Asset TO</p>
                            <p className="text-xs font-bold font-mono text-slate-900">{ind.assetTurnover}x</p>
                          </div>
                          <div>
                            <p className="text-[8px] font-black text-slate-400 uppercase tracking-widest mb-1">DOI</p>
                            <p className="text-xs font-bold font-mono text-slate-900">{Math.round(ind.doi)}d</p>
                          </div>
                          <div>
                            <p className="text-[8px] font-black text-slate-400 uppercase tracking-widest mb-1">DSO</p>
                            <p className="text-xs font-bold font-mono text-slate-900">{Math.round(ind.dso)}d</p>
                          </div>
                          <div>
                            <p className="text-[8px] font-black text-slate-400 uppercase tracking-widest mb-1">DPO</p>
                            <p className="text-xs font-bold font-mono text-slate-900">{Math.round(ind.dpo)}d</p>
                          </div>
                          <div>
                            <p className="text-[8px] font-black text-slate-400 uppercase tracking-widest mb-1">SCM Cost</p>
                            <p className="text-xs font-bold font-mono text-slate-900">{ind.sgaeRatio}%</p>
                          </div>
                          <div>
                            <p className="text-[8px] font-black text-slate-400 uppercase tracking-widest mb-1">Purchasing</p>
                            <p className="text-xs font-bold font-mono text-slate-900">{ind.cogsRatio}%</p>
                          </div>
                        </div>
                      </div>
                    ))}
                  </div>
                </div>

                <div className="bg-slate-900 p-8 rounded-sm text-white border-b-4 border-blue-600">
                  <div className="flex items-center gap-3 text-blue-400 mb-6">
                    <ShieldAlert className="w-4 h-4" />
                    <h4 className="text-[10px] font-black uppercase tracking-[0.2em]">Risk Assessment Hub</h4>
                  </div>
                  <div className="space-y-6">
                    <div>
                      <p className="text-[9px] text-slate-500 uppercase font-black tracking-widest mb-2">C2C Lifecycle Analysis</p>
                      <p className="text-[13px] leading-relaxed text-slate-300">
                        2024년 DSO 및 C2C 지표의 가시적인 개선(826일 → 478일)은 운영 효율성의 청신호입니다. 다만, 신규 설비 투자로 인한 자산 비대화가 ROA를 압박하고 있어 자산 효율성 측면의 정밀 모니터링이 필요합니다.
                      </p>
                    </div>
                    <div className="p-4 bg-slate-800 border border-slate-700/50">
                      <p className="text-[9px] font-black text-blue-400 uppercase mb-2 tracking-widest">Strategic Memo</p>
                      <p className="text-xs italic text-slate-400 leading-relaxed">
                        "C2C의 단기 개선은 고무적이나, 공격적인 CAPEX 집행에 따른 '자산 수익성 정체'가 핵심 리스크입니다. 공급망 효율화(C2C)와 자본 수익성(ROA)의 동시 달성을 위한 전략적 자원 배분이 관건입니다."
                      </p>
                    </div>
                  </div>
                </div>
              </div>
            </motion.div>
          )}

          {activeTab === 'competitor' && (
            <motion.div
              key="competitor"
              initial={{ opacity: 0, y: 15 }}
              animate={{ opacity: 1, y: 0 }}
              exit={{ opacity: 0, y: -15 }}
              className="space-y-8"
            >
              <div className="bg-white border border-slate-200 shadow-sm rounded-sm overflow-hidden">
                <div className="p-10 border-b border-slate-100 flex justify-between items-start bg-slate-50">
                  <div>
                    <h2 className="text-3xl font-black text-slate-900 uppercase tracking-tighter">Strategic Mapping</h2>
                    <p className="text-slate-500 mt-3 font-bold text-xs uppercase tracking-widest flex items-center gap-2">
                       <span className="w-2 h-2 bg-blue-600"></span> Celltrion (Integrated) vs <span className="w-2 h-2 bg-slate-400"></span> Samsung Bio (Pure CDMO)
                    </p>
                  </div>
                  <ArrowRightLeft className="w-12 h-12 text-slate-100" />
                </div>
                
                <div className="grid grid-cols-1 md:grid-cols-2 p-10 gap-12">
                  <section className="space-y-8">
                    <div className="flex items-center gap-4">
                      <div className="w-2 h-10 bg-blue-600"></div>
                      <div>
                        <h3 className="text-xl font-black text-slate-900 uppercase tracking-tighter">Celltrion</h3>
                        <p className="text-[9px] text-blue-600 font-black uppercase tracking-[0.2em]">Vertical Integration</p>
                      </div>
                    </div>
                    <div className="space-y-5">
                      {COMPETITOR_DATA.map((item, idx) => (
                        <div key={idx} className="pb-5 border-b border-slate-50 last:border-0">
                          <p className="text-[9px] font-black text-slate-400 uppercase tracking-widest mb-2">{item.feature}</p>
                          <p className="text-[13px] font-bold text-slate-800 leading-tight">{item.celltrion}</p>
                        </div>
                      ))}
                    </div>
                  </section>

                  <section className="space-y-8">
                    <div className="flex items-center gap-4">
                      <div className="w-2 h-10 bg-slate-400"></div>
                      <div>
                        <h3 className="text-xl font-black text-slate-900 uppercase tracking-tighter">Samsung Bio</h3>
                        <p className="text-[9px] text-slate-500 font-black uppercase tracking-[0.2em]">Pure Service focused</p>
                      </div>
                    </div>
                    <div className="space-y-5">
                      {COMPETITOR_DATA.map((item, idx) => (
                        <div key={idx} className="pb-5 border-b border-slate-50 last:border-0">
                          <p className="text-[9px] font-black text-slate-400 uppercase tracking-widest mb-2">{item.feature}</p>
                          <p className="text-[13px] font-bold text-slate-800 leading-tight">{item.samsungBio}</p>
                        </div>
                      ))}
                    </div>
                  </section>
                </div>

                <div className="px-10 py-10 bg-slate-900 text-white flex flex-col md:flex-row gap-8 items-center">
                  <div className="bg-blue-600 w-16 h-16 shrink-0 flex items-center justify-center rounded-sm shadow-xl">
                    <Info className="w-8 h-8 text-white" />
                  </div>
                  <div>
                    <h4 className="text-[10px] font-black text-blue-400 uppercase tracking-[0.3em] mb-2">Analyst Conclusion</h4>
                    <p className="text-[13px] leading-relaxed text-slate-300 font-medium">
                      고객 데이터 보안과 이해상충 방지는 CDMO 성공의 핵심입니다. 셀트리온은 법적 분리를 넘어서는 **'운영적 중립성(Operational Neutrality)'** 확보를 통해 글로벌 빅파마와의 신뢰 관계를 구축해야 합니다.
                    </p>
                  </div>
                </div>
              </div>
            </motion.div>
          )}
          {activeTab === 'collaboration' && (
            <motion.div
              key="collaboration"
              initial={{ opacity: 0, scale: 0.98 }}
              animate={{ opacity: 1, scale: 1 }}
              exit={{ opacity: 0, scale: 0.98 }}
              className="space-y-6"
            >
              <div className="flex justify-end gap-2">
                <button
                  onClick={() => handleDownloadPDF(synergyRef, 'Coupang_Celltrion_Synergy')}
                  disabled={isExporting}
                  className="flex items-center gap-2 bg-slate-900 text-white px-6 py-3 text-[10px] font-black uppercase tracking-widest hover:bg-slate-800 transition-all shadow-md active:scale-95 disabled:opacity-50"
                >
                  {isExporting ? <RotateCw className="w-3.5 h-3.5 animate-spin" /> : <Download className="w-3.5 h-3.5" />}
                  <span>Export PDF</span>
                </button>
                <button
                  onClick={handleDownloadWord}
                  disabled={isExporting}
                  className="flex items-center gap-2 bg-white text-slate-900 border border-slate-200 px-6 py-3 text-[10px] font-black uppercase tracking-widest hover:bg-slate-50 transition-all shadow-md active:scale-95 disabled:opacity-50"
                >
                  {isExporting ? <RotateCw className="w-3.5 h-3.5 animate-spin" /> : <FileCode className="w-3.5 h-3.5" />}
                  <span>Export Word</span>
                </button>
              </div>

              <div ref={synergyRef} className="space-y-8 p-4 bg-slate-50">
                <div className="grid grid-cols-1 md:grid-cols-12 gap-8">
                {/* Left: Content Card */}
                <div className="md:col-span-12 lg:col-span-7 bg-white p-10 border border-slate-200 shadow-sm rounded-sm">
                  <div className="flex items-center gap-4 mb-8">
                    <div className="bg-slate-900 p-3 rounded-sm">
                      <Truck className="text-white w-6 h-6" />
                    </div>
                    <div>
                      <h2 className="text-2xl font-black text-slate-900 uppercase tracking-tighter">Coupang x Celltrion Collaboration</h2>
                      <p className="text-[10px] text-slate-400 font-bold uppercase tracking-widest">Cold Chain & D2C Innovation Strategy</p>
                    </div>
                  </div>

                  <div className="markdown-body">
                    <Markdown remarkPlugins={[remarkGfm]}>{COLLABORATION_CONTENT}</Markdown>
                  </div>
                </div>

                {/* Right: Simulation Card */}
                <div className="md:col-span-12 lg:col-span-5 space-y-6">
                  <div className="bg-slate-900 p-8 rounded-sm text-white border-b-4 border-blue-600">
                    <h3 className="text-[11px] font-black uppercase tracking-[0.2em] text-blue-400 mb-6 flex items-center gap-2">
                       <Zap className="w-3.5 h-3.5" /> SCM Simulation Results
                    </h3>
                    
                    <div className="space-y-6">
                      {COLLABORATION_SIMULATION_DATA.map((sim, idx) => (
                        <div key={idx} className="space-y-2">
                          <div className="flex justify-between items-end">
                            <span className="text-[10px] font-black text-slate-500 uppercase tracking-widest">{sim.metric}</span>
                            <span className="text-xs font-black text-blue-400">
                              {sim.before} {sim.unit} → <span className="text-white text-base underline underline-offset-4 decoration-blue-600">{sim.after} {sim.unit}</span>
                            </span>
                          </div>
                          <div className="h-2 bg-slate-800 rounded-full overflow-hidden">
                            <motion.div 
                              initial={{ width: 0 }}
                              animate={{ width: `${(sim.after / Math.max(sim.before, sim.after)) * 100}%` }}
                              transition={{ duration: 1, delay: idx * 0.1 }}
                              className="h-full bg-blue-600 rounded-full"
                            />
                          </div>
                          <p className="text-[9px] text-right text-slate-500 font-bold uppercase tracking-wider">
                            Improvement: {Math.abs(((sim.after - sim.before) / sim.before) * 100).toFixed(1)}%
                          </p>
                        </div>
                      ))}
                    </div>

                    <div className="mt-10 p-5 bg-slate-800 border-l-4 border-blue-600">
                      <p className="text-xs italic leading-relaxed text-slate-400">
                        "쿠팡의 물류 자산과 셀트리온의 제품 포트폴리오 결합은 단순 배송 차원을 넘어, 
                        국내 바이오 헬스케어 유통의 새로운 패러다임을 제시할 것입니다."
                      </p>
                    </div>
                  </div>

                  <div className="bg-white p-6 border border-slate-200 rounded-sm">
                    <h4 className="text-[10px] font-black uppercase mb-4 tracking-widest text-slate-400">Implementation Priority</h4>
                    <div className="space-y-3">
                      <div className="p-3 bg-slate-50 border border-slate-100 flex items-center justify-between">
                        <span className="text-[11px] font-bold text-slate-700">Cold Chain Integration</span>
                        <span className="text-[9px] font-black bg-rose-100 text-rose-600 px-2 py-0.5 rounded-sm uppercase">P0 (Critical)</span>
                      </div>
                      <div className="p-3 bg-slate-50 border border-slate-100 flex items-center justify-between">
                        <span className="text-[11px] font-bold text-slate-700">D2C Channel Launch</span>
                        <span className="text-[9px] font-black bg-blue-100 text-blue-600 px-2 py-0.5 rounded-sm uppercase">P1 (High)</span>
                      </div>
                      <div className="p-3 bg-slate-50 border border-slate-100 flex items-center justify-between">
                        <span className="text-[11px] font-bold text-slate-700">Predictive Analytics Sync</span>
                        <span className="text-[9px] font-black bg-slate-200 text-slate-600 px-2 py-0.5 rounded-sm uppercase">P2 (Strategic)</span>
                      </div>
                    </div>
                  </div>
                </div>
              </div>
            </div>
          </motion.div>
          )}
        </AnimatePresence>
      </main>

      {/* Full Report Export Container (Hidden) */}
      <div style={{ position: 'absolute', top: '-9999px', left: '-9999px' }}>
        <div ref={fullReportRef} className="bg-white">
          {/* Page 1: Cover and Intro */}
          <div className="pdf-page bg-white p-20 shadow-none border-b border-slate-100" style={{ width: '800px', minHeight: '1130px' }}>
            <div className="border-b-[12px] border-slate-900 pb-12 mb-12">
              <h1 className="text-5xl font-black text-slate-900 uppercase tracking-tighter leading-none mb-4">Celltrion SCM Strategic Report</h1>
              <div className="flex items-center gap-4">
                <span className="bg-blue-600 text-white text-[10px] font-black px-3 py-1 uppercase tracking-widest">Confidential</span>
                <p className="text-slate-500 font-bold uppercase tracking-widest text-sm">Combined Strategic Fits & Financial Simulation</p>
              </div>
            </div>

            <div className="space-y-12">
              <div className="grid grid-cols-2 gap-12">
                <div>
                  <p className="text-[10px] font-black text-slate-400 uppercase tracking-[0.3em] mb-4">Report Prepared For</p>
                  <p className="text-xl font-black text-slate-900 uppercase tracking-tight">Executive Leadership Team</p>
                  <p className="text-slate-500 font-medium">Celltrion Strategic Planning Group</p>
                </div>
                <div className="text-right">
                  <p className="text-[10px] font-black text-slate-400 uppercase tracking-[0.3em] mb-4">Publication Date</p>
                  <p className="text-xl font-black text-slate-900 font-mono tracking-tight">{new Date().toLocaleDateString()}</p>
                  <p className="text-slate-500 font-medium">Internal Ref: SCM-2024-001</p>
                </div>
              </div>

              <div className="pt-12 border-t border-slate-200">
                 <h2 className="text-2xl font-black text-slate-900 uppercase tracking-tight mb-6">01. Strategic Findings & Analysis</h2>
                 <div className="markdown-body text-sm leading-relaxed text-slate-800">
                   <Markdown remarkPlugins={[remarkGfm]}>{REPORT_CONTENT.split('### **2.')[0]}</Markdown>
                 </div>
              </div>
            </div>

            <div className="mt-auto pt-24 text-[10px] text-slate-400 font-bold uppercase tracking-widest border-t border-slate-100 text-center">
              © {new Date().getFullYear()} Celltrion Inc. All Rights Reserved. Page 1
            </div>
          </div>

          {/* Page 2: Detailed Analysis Continued */}
          <div className="pdf-page bg-white p-20 shadow-none border-b border-slate-100" style={{ width: '800px', minHeight: '1130px' }}>
             <div className="markdown-body text-sm leading-relaxed text-slate-800">
               <Markdown remarkPlugins={[remarkGfm]}>{'### **2.' + REPORT_CONTENT.split('### **2.')[1]}</Markdown>
             </div>
             <div className="mt-auto pt-24 text-[10px] text-slate-400 font-bold uppercase tracking-widest border-t border-slate-100 text-center">
              © {new Date().getFullYear()} Celltrion Inc. All Rights Reserved. Page 2
            </div>
          </div>

          {/* Page 3: Synergy Strategy */}
          <div className="pdf-page bg-white p-20 shadow-none border-b border-slate-100" style={{ width: '800px', minHeight: '1130px' }}>
            <h2 className="text-3xl font-black text-blue-600 uppercase tracking-tight mb-12 border-b-4 border-blue-600 pb-4 inline-block">02. Synergy Innovation</h2>
            <div className="markdown-body text-sm leading-relaxed text-slate-800 mb-12 text-justify">
              <Markdown remarkPlugins={[remarkGfm]}>{COLLABORATION_CONTENT}</Markdown>
            </div>

            <div className="bg-slate-900 p-8 rounded-sm text-white">
              <h3 className="text-xs font-black uppercase mb-6 tracking-widest text-blue-400">Simulation Projections (Coupang Collab)</h3>
              <div className="grid grid-cols-2 gap-8">
                {COLLABORATION_SIMULATION_DATA.map((sim: any, i) => (
                  <div key={i} className="border-b border-slate-700 pb-4">
                    <p className="text-[10px] font-bold text-slate-400 uppercase tracking-widest mb-1">{sim.metric}</p>
                    <div className="flex items-baseline gap-2">
                      <p className="text-xl font-black text-slate-400 font-mono tracking-tighter line-through">{sim.before}{sim.unit}</p>
                      <p className="text-2xl font-black text-white font-mono tracking-tighter">→ {sim.after}{sim.unit}</p>
                    </div>
                  </div>
                ))}
              </div>
            </div>

            <div className="mt-auto pt-24 text-[10px] text-slate-400 font-bold uppercase tracking-widest border-t border-slate-100 text-center">
              © {new Date().getFullYear()} Celltrion Inc. All Rights Reserved. Page 3
            </div>
          </div>

          {/* Page 4: Competitive Mapping */}
          <div className="pdf-page bg-white p-20 shadow-none border-b border-slate-100" style={{ width: '800px', minHeight: '1130px' }}>
             <h2 className="text-3xl font-black text-slate-400 uppercase tracking-tight mb-12 border-b-4 border-slate-400 pb-4 inline-block">03. Competitive Benchmarks</h2>
             <div className="overflow-hidden border border-slate-200 rounded-sm">
               <table className="w-full text-xs border-collapse">
                 <thead>
                   <tr className="bg-slate-900 text-white">
                      <th className="p-4 border border-slate-800 text-left uppercase tracking-widest">Strategic Feature</th>
                      <th className="p-4 border border-slate-800 text-left uppercase tracking-widest">Celltrion (Combined)</th>
                      <th className="p-4 border border-slate-800 text-left uppercase tracking-widest">Samsung Biologics</th>
                   </tr>
                 </thead>
                 <tbody>
                   {COMPETITOR_DATA.map((item, idx) => (
                     <tr key={idx} className={idx % 2 === 0 ? 'bg-white' : 'bg-slate-50'}>
                        <td className="p-4 border border-slate-200 font-bold text-slate-900 bg-slate-100/50">{item.feature}</td>
                        <td className="p-4 border border-slate-200 text-slate-700 leading-relaxed font-medium">{item.celltrion}</td>
                        <td className="p-4 border border-slate-200 text-slate-600 leading-relaxed">{item.samsungBio}</td>
                     </tr>
                   ))}
                 </tbody>
               </table>
             </div>

             <div className="mt-12 p-6 bg-amber-50 border-l-4 border-amber-400">
               <p className="text-[10px] font-black text-amber-700 uppercase tracking-widest mb-2">Analyst Note</p>
               <p className="text-xs text-amber-900 leading-relaxed font-medium italic">
                 "삼성바이오로직스의 압도적 CAPA 우위 대비, 셀트리온은 '바이오시밀러-신약-CDMO'를 포괄하는 수직계열화된 유연성이 강점입니다. 유통망 직접 지배(쿠팡 협업 등)가 실현될 경우 순수 CDMO 모델 대비 높은 마진 방어가 가능할 것으로 분석됩니다."
               </p>
             </div>

             <div className="mt-auto pt-24 text-[10px] text-slate-400 font-bold uppercase tracking-widest border-t border-slate-100 text-center">
              © {new Date().getFullYear()} Celltrion Inc. All Rights Reserved. Page 4
            </div>
          </div>
        </div>
      </div>

      {/* Footer */}
      <footer className="bg-slate-900 text-white px-8 py-8 flex flex-col md:flex-row items-center justify-between border-t border-slate-800">
        <div className="flex flex-col gap-1">
          <p className="text-[9px] font-black uppercase tracking-widest text-slate-500">FY2026 STRATEGIC REPORT DATASET</p>
          <p className="text-[10px] text-slate-400 font-bold uppercase tracking-tight">Celltrion SCM Strategic Planning Team</p>
        </div>
        <div className="flex gap-8 mt-6 md:mt-0 uppercase font-black text-[9px] tracking-[0.1em] text-slate-500">
          <a href="#" className="hover:text-blue-400 transition-colors">Internal Portal</a>
          <a href="#" className="hover:text-blue-400 transition-colors">SCM Standards</a>
          <span className="text-rose-900 font-black">STRICTLY PRIVILEGED</span>
        </div>
      </footer>
    </div>
  );
}

function MetricCard({ label, value, unit, accent, trend, isUp }: any) {
  return (
    <div className={`p-4 bg-white border border-slate-200 border-t-4 ${accent} shadow-sm rounded-sm`}>
      <div className="flex justify-between items-start mb-4">
        <p className="text-[9px] font-black text-slate-400 uppercase tracking-widest">{label}</p>
        <div className={`text-[9px] font-black uppercase tracking-tighter px-1.5 py-0.5 rounded-sm ${isUp && trend !== 'Total' ? 'bg-rose-50 text-rose-600' : 'bg-emerald-50 text-emerald-600'}`}>
           {trend}
        </div>
      </div>
      <div className="flex items-baseline gap-1">
        <span className="text-2xl font-black text-slate-900 tracking-tighter font-mono">{value}</span>
        <span className="text-[10px] font-bold text-slate-400 uppercase tracking-widest">{unit}</span>
      </div>
    </div>
  );
}
