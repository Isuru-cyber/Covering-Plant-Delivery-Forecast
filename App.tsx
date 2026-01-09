
import React, { useState, useMemo } from 'react';
import { 
  Upload, 
  FileSpreadsheet, 
  RefreshCw, 
  Play, 
  FileDown, 
  CheckCircle2, 
  AlertCircle, 
  Table as TableIcon,
  BarChart3,
  ListOrdered,
  Target
} from 'lucide-react';
import { parseExcelFile, formatNumber } from './utils/excelHelper';
import { SourceRow, SheetType, ReportConfig, ConsolidatedData, ViewTab, SummaryItem } from './types';
import * as XLSX from 'xlsx';

/**
 * Custom Responsive Bar Chart Component using Tailwind and Divs
 */
const MetricBarChart: React.FC<{ 
  data: SummaryItem[], 
  title: string, 
  metric: 'qty' | 'value',
  color: string 
}> = ({ data, title, metric, color }) => {
  const maxValue = useMemo(() => Math.max(...data.map(d => d[metric]), 1), [data, metric]);

  return (
    <div className="bg-white rounded-xl shadow-md border border-gray-200 p-6 flex flex-col h-full">
      <div className="flex items-center justify-between mb-6">
        <h3 className="text-sm font-black text-gray-900 uppercase tracking-wider flex items-center">
          <Target className={`w-4 h-4 mr-2 ${metric === 'qty' ? 'text-blue-500' : 'text-emerald-500'}`} />
          {title} ({metric.toUpperCase()})
        </h3>
      </div>
      <div className="flex-1 flex flex-col space-y-3 overflow-y-auto max-h-[350px] pr-2 custom-scrollbar">
        {data.map((item) => {
          const percentage = (item[metric] / maxValue) * 100;
          return (
            <div key={item.label} className="group">
              <div className="flex justify-between items-center mb-1">
                <span className="text-[10px] font-bold text-gray-500 truncate max-w-[140px]" title={item.label}>
                  {item.label}
                </span>
                <span className="text-[10px] font-mono font-black text-gray-700">
                  {formatNumber(item[metric])}
                </span>
              </div>
              <div className="h-2 bg-gray-100 rounded-full overflow-hidden">
                <div 
                  className={`h-full rounded-full transition-all duration-700 ease-out ${color}`}
                  style={{ width: `${Math.max(percentage, 1)}%` }}
                />
              </div>
            </div>
          );
        })}
      </div>
    </div>
  );
};

const App: React.FC = () => {
  const [ouFile, setOuFile] = useState<File | null>(null);
  const [stFile, setStFile] = useState<File | null>(null);
  const [report, setReport] = useState<ReportConfig | null>(null);
  const [activeTab, setActiveTab] = useState<ViewTab>('pivot');
  const [isProcessing, setIsProcessing] = useState(false);
  const [error, setError] = useState<string | null>(null);

  const handleFileChange = (e: React.ChangeEvent<HTMLInputElement>, type: SheetType) => {
    if (e.target.files && e.target.files[0]) {
      if (type === SheetType.OU) setOuFile(e.target.files[0]);
      else setStFile(e.target.files[0]);
      setError(null);
    }
  };

  const processData = async () => {
    if (!ouFile || !stFile) {
      setError("Please select both OU and ST files to proceed.");
      return;
    }

    setIsProcessing(true);
    setError(null);

    try {
      const ouData = await parseExcelFile(ouFile, SheetType.OU);
      const stData = await parseExcelFile(stFile, SheetType.ST);

      const combined = [...ouData, ...stData];
      const consolidated: ConsolidatedData = {};
      const uniqueDates = new Set<string>();
      const uniqueCustomers = new Set<string>();

      const custTotals: Record<string, { qty: number; value: number }> = {};
      const dateTotals: Record<string, { qty: number; value: number }> = {};

      combined.forEach((row) => {
        const { customer, date, qty, value } = row;
        uniqueDates.add(date);
        uniqueCustomers.add(customer);

        if (!consolidated[customer]) consolidated[customer] = {};
        if (!consolidated[customer][date]) consolidated[customer][date] = { qty: 0, value: 0 };
        consolidated[customer][date].qty += qty;
        consolidated[customer][date].value += value;

        if (!custTotals[customer]) custTotals[customer] = { qty: 0, value: 0 };
        custTotals[customer].qty += qty;
        custTotals[customer].value += value;

        if (!dateTotals[date]) dateTotals[date] = { qty: 0, value: 0 };
        dateTotals[date].qty += qty;
        dateTotals[date].value += value;
      });

      const sortedDates = Array.from(uniqueDates).sort();
      const sortedCustomers = Array.from(uniqueCustomers).sort();

      setReport({
        dates: sortedDates,
        customers: sortedCustomers,
        data: consolidated,
        customerSummaries: sortedCustomers.map(c => ({ label: c, qty: custTotals[c].qty, value: custTotals[c].value })),
        dateSummaries: sortedDates.map(d => ({ label: d, qty: dateTotals[d].qty, value: dateTotals[d].value }))
      });
      setActiveTab('pivot');
    } catch (err) {
      setError("Error processing worksheets. Please check column mapping.");
      console.error(err);
    } finally {
      setIsProcessing(false);
    }
  };

  const reset = () => {
    setOuFile(null);
    setStFile(null);
    setReport(null);
    setError(null);
    setActiveTab('pivot');
  };

  const downloadReport = () => {
    if (!report) return;

    const wb = XLSX.utils.book_new();
    
    // Pivot Matrix Sheet
    const pivotRows = [
      ["Customer Name", ...report.dates.flatMap(d => [d, ""])],
      ["", ...report.dates.flatMap(() => ["Quantity", "Value"])]
    ];

    report.customers.forEach(customer => {
      const row = [customer];
      report.dates.forEach(date => {
        const entry = report.data[customer]?.[date];
        row.push(entry ? entry.qty : 0);
        row.push(entry ? entry.value : 0);
      });
      pivotRows.push(row);
    });

    const wsPivot = XLSX.utils.aoa_to_sheet(pivotRows);
    wsPivot['!cols'] = [{ wch: 40 }, ...report.dates.flatMap(() => [{ wpx: 100 }, { wpx: 100 }])];
    wsPivot['!merges'] = report.dates.map((_, i) => ({ s: { r: 0, c: 1 + i * 2 }, e: { r: 0, c: 2 + i * 2 } }));

    // Apply number formats
    Object.keys(wsPivot).forEach(cell => {
      if (cell[0] === '!' || cell.startsWith('A')) return;
      const rowNum = parseInt(cell.substring(1));
      if (rowNum > 2) wsPivot[cell].z = '#,##0.00';
    });

    XLSX.utils.book_append_sheet(wb, wsPivot, "Pivot Matrix");

    // Summary Tables Sheet
    const summaryRows = [
      ["Customer Performance Summary"],
      ["Customer Name", "Total Quantity", "Total Value"],
      ...report.customerSummaries.map(s => [s.label, s.qty, s.value]),
      [],
      ["Delivery Date Trends"],
      ["Date", "Total Quantity", "Total Value"],
      ...report.dateSummaries.map(s => [s.label, s.qty, s.value])
    ];
    const wsSummary = XLSX.utils.aoa_to_sheet(summaryRows);
    wsSummary['!cols'] = [{ wch: 40 }, { wpx: 150 }, { wpx: 150 }];
    Object.keys(wsSummary).forEach(cell => {
      if (cell[0] === '!' || cell.startsWith('A')) return;
      wsSummary[cell].z = '#,##0.00';
    });
    XLSX.utils.book_append_sheet(wb, wsSummary, "Summary Tables");

    XLSX.writeFile(wb, "Covering_Plant_Forecast_Report.xlsx");
  };

  return (
    <div className="min-h-screen bg-[#F8FAFC] flex flex-col items-center pb-12">
      {/* Header Bar */}
      <header className="w-full bg-white border-b border-gray-200 py-6 px-4 md:px-12 flex flex-col md:flex-row items-center justify-between sticky top-0 z-50 shadow-sm">
        <div className="flex items-center space-x-4 mb-4 md:mb-0">
          <div className="p-3 bg-amber-700 rounded-xl shadow-lg">
             <FileSpreadsheet className="w-8 h-8 text-white" />
          </div>
          <div>
            <h1 className="text-2xl font-black text-gray-900 leading-tight">Covering Plant</h1>
            <p className="text-[10px] font-black text-amber-700 uppercase tracking-[0.3em]">Delivery Forecast</p>
          </div>
        </div>
        
        {report && (
          <div className="flex bg-gray-100 p-1.5 rounded-2xl border border-gray-200 shadow-inner overflow-x-auto max-w-full no-scrollbar">
            <button 
              onClick={() => setActiveTab('pivot')}
              className={`flex items-center px-4 py-2.5 rounded-xl text-[10px] font-black tracking-widest uppercase transition-all whitespace-nowrap ${activeTab === 'pivot' ? 'bg-amber-600 text-white shadow-md' : 'text-gray-500 hover:text-gray-800'}`}
            >
              <TableIcon className="w-4 h-4 mr-2" />
              Pivot Matrix
            </button>
            <button 
              onClick={() => setActiveTab('analysis')}
              className={`flex items-center px-4 py-2.5 rounded-xl text-[10px] font-black tracking-widest uppercase transition-all whitespace-nowrap ${activeTab === 'analysis' ? 'bg-amber-600 text-white shadow-md' : 'text-gray-500 hover:text-gray-800'}`}
            >
              <BarChart3 className="w-4 h-4 mr-2" />
              Summary Analysis
            </button>
            <button 
              onClick={() => setActiveTab('tables')}
              className={`flex items-center px-4 py-2.5 rounded-xl text-[10px] font-black tracking-widest uppercase transition-all whitespace-nowrap ${activeTab === 'tables' ? 'bg-amber-600 text-white shadow-md' : 'text-gray-500 hover:text-gray-800'}`}
            >
              <ListOrdered className="w-4 h-4 mr-2" />
              Summary Tables
            </button>
          </div>
        )}
      </header>

      <main className="w-full max-w-7xl p-6 md:p-10 space-y-10">
        {/* Upload Section */}
        <section className="bg-white rounded-[2rem] shadow-xl border border-gray-100 p-8">
          <div className="grid grid-cols-1 md:grid-cols-2 gap-8 mb-8">
            {[SheetType.OU, SheetType.ST].map((type) => (
              <div key={type} className="flex flex-col group">
                <label className="text-[11px] font-black text-gray-400 uppercase tracking-widest mb-3 flex items-center">
                  <span className={`w-2 h-2 rounded-full mr-2 ${type === SheetType.OU ? 'bg-amber-600' : 'bg-amber-800'}`}></span>
                  {type} SOURCE
                </label>
                <div className={`relative border-2 border-dashed rounded-[1.5rem] p-8 transition-all text-center ${
                  (type === SheetType.OU ? ouFile : stFile) 
                    ? 'border-emerald-500 bg-emerald-50/20' 
                    : 'border-gray-200 hover:border-amber-600 hover:bg-amber-50/30'
                }`}>
                  <input
                    type="file"
                    accept=".xlsx, .xls"
                    onChange={(e) => handleFileChange(e, type)}
                    className="absolute inset-0 w-full h-full opacity-0 cursor-pointer z-10"
                  />
                  <div className="flex flex-col items-center">
                    {(type === SheetType.OU ? ouFile : stFile) ? (
                      <>
                        <div className="p-3 bg-emerald-100 rounded-full mb-3">
                          <CheckCircle2 className="w-6 h-6 text-emerald-600" />
                        </div>
                        <p className="text-xs font-black text-emerald-900 truncate px-4">{(type === SheetType.OU ? ouFile : stFile)?.name}</p>
                      </>
                    ) : (
                      <>
                        <div className="p-3 bg-gray-50 rounded-full mb-3 group-hover:bg-amber-100 transition-colors">
                          <Upload className="w-6 h-6 text-gray-300 group-hover:text-amber-700" />
                        </div>
                        <p className="text-[11px] font-bold text-gray-400">Select {type} Data</p>
                      </>
                    )}
                  </div>
                </div>
              </div>
            ))}
          </div>

          {error && (
            <div className="bg-red-50 border border-red-200 p-4 rounded-xl mb-8 flex items-center text-red-700 font-bold text-xs uppercase tracking-wider">
              <AlertCircle className="w-4 h-4 mr-3" />
              {error}
            </div>
          )}

          <div className="flex flex-wrap items-center gap-4 pt-6 border-t border-gray-100">
            <button
              onClick={processData}
              disabled={isProcessing || !ouFile || !stFile}
              className="flex items-center space-x-2 bg-amber-700 hover:bg-amber-800 disabled:bg-gray-200 disabled:cursor-not-allowed text-white px-8 py-4 rounded-xl font-black text-[11px] uppercase tracking-[0.2em] shadow-lg transition-all"
            >
              {isProcessing ? <RefreshCw className="w-4 h-4 animate-spin" /> : <Play className="w-4 h-4" />}
              <span>Process Forecast</span>
            </button>
            <button
              onClick={reset}
              className="flex items-center space-x-2 bg-white hover:bg-gray-100 text-gray-600 border border-gray-200 px-8 py-4 rounded-xl font-black text-[11px] uppercase tracking-[0.2em] transition-all"
            >
              <RefreshCw className="w-4 h-4" />
              <span>Reset</span>
            </button>
            {report && (
              <button
                onClick={downloadReport}
                className="flex items-center space-x-2 bg-emerald-700 hover:bg-emerald-800 text-white px-8 py-4 rounded-xl font-black text-[11px] uppercase tracking-[0.2em] shadow-lg ml-auto transition-all"
              >
                <FileDown className="w-4 h-4" />
                <span>Export Excel</span>
              </button>
            )}
          </div>
        </section>

        {/* Content Area */}
        {report && (
          <div className="animate-in fade-in slide-in-from-bottom-6 duration-700">
            {activeTab === 'pivot' && (
              <div className="bg-white rounded-[2rem] shadow-2xl border border-gray-100 overflow-hidden">
                <div className="overflow-x-auto max-h-[65vh] overflow-y-auto custom-scrollbar">
                  <table className="w-full border-separate border-spacing-0">
                    <thead className="sticky top-0 z-40">
                      {/* Delivery Date Headers */}
                      <tr>
                        <th className="sticky left-0 z-50 bg-[#D2B48C] border-b border-r border-amber-900/10 px-6 py-6 text-center align-middle font-black text-amber-950 text-[11px] tracking-widest uppercase min-w-[280px]">
                          CUSTOMER NAME
                        </th>
                        {report.dates.map((date) => (
                          <th 
                            key={date} 
                            colSpan={2} 
                            className="bg-[#D2B48C] border-b border-r border-amber-900/10 px-4 py-6 text-center align-middle font-black text-amber-950 text-[11px] tracking-[0.15em] uppercase whitespace-nowrap"
                          >
                            {date}
                          </th>
                        ))}
                      </tr>
                      {/* Metric Headers */}
                      <tr>
                        <th className="sticky left-0 z-50 bg-[#D2B48C] border-b border-r border-amber-900/10 h-12 shadow-sm"></th>
                        {report.dates.map((date) => (
                          <React.Fragment key={`sub-${date}`}>
                            <th className="bg-[#D2B48C] border-b border-r border-amber-900/10 py-3 text-center align-middle font-bold text-amber-900 text-[9px] uppercase w-[100px] min-w-[100px]">
                              Quantity
                            </th>
                            <th className="bg-[#D2B48C] border-b border-r border-amber-900/10 py-3 text-center align-middle font-bold text-amber-900 text-[9px] uppercase w-[100px] min-w-[100px]">
                              Value
                            </th>
                          </React.Fragment>
                        ))}
                      </tr>
                    </thead>
                    <tbody>
                      {report.customers.map((customer, idx) => (
                        <tr key={customer} className={idx % 2 === 0 ? 'bg-white hover:bg-amber-50/20' : 'bg-gray-50/40 hover:bg-amber-50/20'}>
                          <td className="sticky left-0 z-20 bg-inherit border-b border-r border-gray-100 px-6 py-4 font-black text-gray-800 text-[11px] whitespace-nowrap shadow-sm">
                            {customer}
                          </td>
                          {report.dates.map((date) => {
                            const entry = report.data[customer]?.[date];
                            return (
                              <React.Fragment key={`${customer}-${date}`}>
                                <td className="border-b border-r border-gray-100 px-4 py-4 text-right font-mono text-[11px] text-blue-600 w-[100px]">
                                  {entry ? formatNumber(entry.qty) : '-'}
                                </td>
                                <td className="border-b border-r border-gray-100 px-4 py-4 text-right font-mono text-[11px] text-emerald-700 font-black w-[100px]">
                                  {entry ? formatNumber(entry.value) : '-'}
                                </td>
                              </React.Fragment>
                            );
                          })}
                        </tr>
                      ))}
                    </tbody>
                  </table>
                </div>
              </div>
            )}

            {activeTab === 'analysis' && (
              <div className="grid grid-cols-1 gap-12">
                {/* Visual Charts Section */}
                <div className="space-y-6">
                  <div className="flex items-center space-x-2 px-2">
                    <div className="w-1.5 h-6 bg-amber-600 rounded-full"></div>
                    <h2 className="text-sm font-black text-gray-800 uppercase tracking-widest">Customer Distribution Graphs</h2>
                  </div>
                  <div className="grid grid-cols-1 lg:grid-cols-2 gap-8">
                    <MetricBarChart 
                      data={report.customerSummaries} 
                      title="Customer Demand (Qty)" 
                      metric="qty" 
                      color="bg-gradient-to-r from-blue-400 to-blue-600 shadow-sm"
                    />
                    <MetricBarChart 
                      data={report.customerSummaries} 
                      title="Customer Value contribution" 
                      metric="value" 
                      color="bg-gradient-to-r from-emerald-400 to-emerald-600 shadow-sm"
                    />
                  </div>
                </div>

                <div className="space-y-6">
                  <div className="flex items-center space-x-2 px-2">
                    <div className="w-1.5 h-6 bg-amber-800 rounded-full"></div>
                    <h2 className="text-sm font-black text-gray-800 uppercase tracking-widest">Temporal Analysis Graphs</h2>
                  </div>
                  <div className="grid grid-cols-1 lg:grid-cols-2 gap-8">
                    <MetricBarChart 
                      data={report.dateSummaries} 
                      title="Daily Forecasted Qty" 
                      metric="qty" 
                      color="bg-gradient-to-r from-indigo-400 to-indigo-600 shadow-sm"
                    />
                    <MetricBarChart 
                      data={report.dateSummaries} 
                      title="Daily Forecasted Value" 
                      metric="value" 
                      color="bg-gradient-to-r from-teal-400 to-teal-600 shadow-sm"
                    />
                  </div>
                </div>
              </div>
            )}

            {activeTab === 'tables' && (
              <div className="grid grid-cols-1 lg:grid-cols-2 gap-10">
                {/* Customer Table */}
                <div className="bg-white rounded-[1.5rem] shadow-xl border border-gray-100 overflow-hidden">
                  <div className="bg-[#D2B48C] px-6 py-4 border-b border-amber-900/10">
                    <h3 className="text-xs font-black text-amber-950 uppercase tracking-widest">Customer Wise Summary</h3>
                  </div>
                  <div className="overflow-x-auto">
                    <table className="w-full">
                      <thead>
                        <tr className="bg-amber-50">
                          <th className="px-6 py-3 text-left text-[10px] font-black text-amber-800 uppercase tracking-tighter">Customer Name</th>
                          <th className="px-6 py-3 text-right text-[10px] font-black text-amber-800 uppercase tracking-tighter">Total Qty</th>
                          <th className="px-6 py-3 text-right text-[10px] font-black text-amber-800 uppercase tracking-tighter">Total Value</th>
                        </tr>
                      </thead>
                      <tbody className="divide-y divide-gray-100">
                        {report.customerSummaries.map((s, idx) => (
                          <tr key={s.label} className={idx % 2 === 0 ? 'bg-white' : 'bg-gray-50/50'}>
                            <td className="px-6 py-4 text-[11px] font-black text-gray-700">{s.label}</td>
                            <td className="px-6 py-4 text-[11px] text-right font-mono text-blue-600 font-bold">{formatNumber(s.qty)}</td>
                            <td className="px-6 py-4 text-[11px] text-right font-mono text-emerald-700 font-black">{formatNumber(s.value)}</td>
                          </tr>
                        ))}
                      </tbody>
                    </table>
                  </div>
                </div>

                {/* Date Table */}
                <div className="bg-white rounded-[1.5rem] shadow-xl border border-gray-100 overflow-hidden h-fit">
                  <div className="bg-[#D2B48C] px-6 py-4 border-b border-amber-900/10">
                    <h3 className="text-xs font-black text-amber-950 uppercase tracking-widest">Date Wise Summary</h3>
                  </div>
                  <div className="overflow-x-auto">
                    <table className="w-full">
                      <thead>
                        <tr className="bg-amber-50">
                          <th className="px-6 py-3 text-left text-[10px] font-black text-amber-800 uppercase tracking-tighter">Delivery Date</th>
                          <th className="px-6 py-3 text-right text-[10px] font-black text-amber-800 uppercase tracking-tighter">Forecast Qty</th>
                          <th className="px-6 py-3 text-right text-[10px] font-black text-amber-800 uppercase tracking-tighter">Forecast Value</th>
                        </tr>
                      </thead>
                      <tbody className="divide-y divide-gray-100">
                        {report.dateSummaries.map((s, idx) => (
                          <tr key={s.label} className={idx % 2 === 0 ? 'bg-white' : 'bg-gray-50/50'}>
                            <td className="px-6 py-4 text-[11px] font-black text-gray-700 uppercase">{s.label}</td>
                            <td className="px-6 py-4 text-[11px] text-right font-mono text-blue-600 font-bold">{formatNumber(s.qty)}</td>
                            <td className="px-6 py-4 text-[11px] text-right font-mono text-emerald-700 font-black">{formatNumber(s.value)}</td>
                          </tr>
                        ))}
                      </tbody>
                    </table>
                  </div>
                </div>
              </div>
            )}
          </div>
        )}

        {/* Empty Placeholder */}
        {!report && !isProcessing && (
          <div className="py-24 bg-white rounded-[3rem] border-4 border-dashed border-gray-100 flex flex-col items-center justify-center text-center px-6 transition-all group hover:bg-amber-50/10">
            <div className="w-24 h-24 bg-gray-50 rounded-[2rem] flex items-center justify-center mb-6 group-hover:scale-110 transition-transform">
              <FileSpreadsheet className="w-12 h-12 text-gray-200" />
            </div>
            <h3 className="text-2xl font-black text-gray-300 mb-2 uppercase tracking-widest">System Ready</h3>
            <p className="max-w-md text-[11px] text-gray-400 font-bold uppercase tracking-wider leading-relaxed">
              Upload OU & ST datasets to activate the delivery forecast analytics hub.
            </p>
          </div>
        )}

        {/* Processing Placeholder */}
        {isProcessing && (
          <div className="py-24 flex flex-col items-center justify-center text-center">
            <div className="relative w-32 h-32 mb-10">
              <div className="absolute inset-0 border-[12px] border-amber-100 rounded-full"></div>
              <div className="absolute inset-0 border-[12px] border-amber-700 rounded-full border-t-transparent animate-spin"></div>
            </div>
            <h3 className="text-xl font-black text-amber-950 uppercase tracking-[0.4em]">Compiling Datasets</h3>
            <p className="text-amber-600/60 font-black mt-2 text-[10px] uppercase tracking-widest">Normalizing multidimensional attributes...</p>
          </div>
        )}
      </main>

      <footer className="w-full max-w-7xl mt-auto pb-12 text-center border-t border-gray-200 pt-10">
        <div className="flex justify-center space-x-2 mb-4">
          <div className="w-1.5 h-1.5 rounded-full bg-amber-300"></div>
          <div className="w-1.5 h-1.5 rounded-full bg-amber-500"></div>
          <div className="w-1.5 h-1.5 rounded-full bg-amber-700"></div>
        </div>
        <p className="text-[10px] text-gray-400 font-black uppercase tracking-[0.4em]">
          COVERING PLANT DELIVERY FORECAST v4.0 • SECURE ANALYTICS
        </p>
      </footer>
    </div>
  );
};

export default App;
