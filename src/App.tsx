import React, { useState, useMemo, useRef } from 'react';
import * as XLSX from 'xlsx';
import { 
  FileSpreadsheet, 
  Users, 
  CheckCircle2, 
  XCircle, 
  Calendar, 
  TrendingUp, 
  ClipboardList,
  Upload,
  ArrowRight,
  RotateCcw,
  History,
  Download,
  Plus,
  Edit2,
  Trash2,
  HelpCircle
} from 'lucide-react';
import { motion, AnimatePresence } from 'motion/react';
import { Employee } from './types';
import { cn, formatDate } from './lib/utils';

export default function App() {
  const [employees, setEmployees] = useState<Record<string, Partial<Employee>>>({});
  const [targetCount, setTargetCount] = useState<number>(5);
  const [activeTab, setActiveTab] = useState<'import' | 'results'>('import');
  const [lastAssigned, setLastAssigned] = useState<string[]>([]);

  const fileInputRefPerformance = useRef<HTMLInputElement>(null);
  const fileInputRefAttendance = useRef<HTMLInputElement>(null);
  const fileInputRefHistory = useRef<HTMLInputElement>(null);

  // Clean and align employee ID strings
  const normalizeId = (val: any): string => {
    if (val === null || val === undefined) return '';
    let str = String(val).trim();
    // Strip trailing decimals like "101.0" that Excel sometimes outputs
    if (str.endsWith('.0')) {
      str = str.substring(0, str.length - 2);
    }
    // Remove leading zeroes so "00123" matches "123" or "0123"
    const standard = str.replace(/^0+/, '');
    return standard || str;
  };

  // Parse Excel / CSV Files with robust, non-strict mapping keys
  const handleFileUpload = async (e: React.ChangeEvent<HTMLInputElement>, type: 'performance' | 'attendance' | 'history') => {
    const file = e.target.files?.[0];
    if (!file) return;

    console.log(`[Import] Uploading sheet "${file.name}" for type: ${type}`);

    const reader = new FileReader();
    reader.onload = (evt) => {
      try {
        const dataBuffer = evt.target?.result;
        // Specify cellDates: true so that XLSX parses dates directly where possible
        const wb = XLSX.read(dataBuffer, { type: 'array', cellDates: true });
        const wsname = wb.SheetNames[0];
        const ws = wb.Sheets[wsname];
        const data = XLSX.utils.sheet_to_json(ws) as any[];

        if (data.length === 0) {
          alert(`The sheet "${file.name}" contains no readable rows.`);
          return;
        }

        console.log("[Import] First raw row parsed: ", data[0]);

        setEmployees(prev => {
          const newEmployees = { ...prev };

          data.forEach((row, rowIndex) => {
            const keys = Object.keys(row);
            
            // 1. Locate ID Key dynamically
            const idKey = keys.find(k => {
              const lk = k.toLowerCase().replace(/[^a-z0-9]/g, '');
              return lk === 'id' || lk === 'employeeid' || lk === 'emp' || lk === 'badge' || lk === 'badgenumber' || lk === 'nbr' || lk.includes('id') || lk.includes('badge') || lk.includes('num');
            }) || keys[0];

            const rawId = row[idKey];
            if (rawId === undefined || rawId === null) return;
            const id = normalizeId(rawId);
            if (!id || id.toLowerCase() === 'undefined') return;

            // 2. Locate Name Key dynamically
            const nameKey = keys.find(k => {
              const lk = k.toLowerCase().replace(/[^a-z0-9]/g, '');
              return lk === 'name' || lk === 'employeename' || lk === 'fullname' || lk.includes('name');
            }) || keys[1];
            const name = row[nameKey] ? String(row[nameKey]).trim() : `Employee ${id}`;

            // Initialize record securely if it doesn't exist
            if (!newEmployees[id]) {
              newEmployees[id] = {
                id,
                name,
                pickingPerformance: 0,
                attendedFullShift: false,
                lastSideWorkDate: null
              };
            } else {
              // Update name if we parsed a real name
              if (name && !name.startsWith('Employee ') && newEmployees[id].name?.startsWith('Employee ')) {
                newEmployees[id].name = name;
              }
            }

            // 3. Process data by type with high-grade fallback heuristics
            if (type === 'performance') {
              const perfKey = keys.find(k => {
                const lk = k.toLowerCase().replace(/[^a-z0-9%]/g, '');
                return lk.includes('performance') || lk.includes('rate') || lk.includes('perc') || lk.includes('picking') || lk.includes('%') || lk.includes('prod') || lk.includes('efficiency');
              });

              if (perfKey) {
                let val = row[perfKey];
                if (typeof val === 'string') {
                  val = parseFloat(val.replace(/[^\d.-]/g, ''));
                }
                // Convert decimal format (e.g., 1.05) to % values (e.g., 105)
                if (typeof val === 'number' && val > 0 && val < 5) {
                  val = val * 100;
                }
                newEmployees[id].pickingPerformance = val || 0;
              } else {
                // Heuristic Fallback: look for any number > 40 in columns that are not the ID
                const fallbackKey = keys.find(k => k !== idKey && typeof row[k] === 'number' && row[k] > 40);
                if (fallbackKey) {
                  let val = row[fallbackKey];
                  if (val > 0 && val < 5) val = val * 100;
                  newEmployees[id].pickingPerformance = val;
                }
              }
            } 
            else if (type === 'attendance') {
              const attKey = keys.find(k => {
                const lk = k.toLowerCase().replace(/[^a-z0-9]/g, '');
                return lk.includes('shift') || lk.includes('attendance') || lk.includes('status') || lk.includes('present') || lk.includes('gta') || lk.includes('full') || lk.includes('worked');
              });

              if (attKey) {
                const val = String(row[attKey]).toLowerCase().trim();
                newEmployees[id].attendedFullShift = 
                  ['yes', 'present', 'complete', 'y', '1', 'true', 'full', 'attended', 'worked', 'attended full shift'].includes(val) ||
                  val.includes('yes') || val.includes('present') || val.includes('full') || val === '1';
              } else {
                // Heuristic Fallback: check strings for common shift completions
                const anyWorked = keys.some(k => {
                  const valStr = String(row[k]).toLowerCase();
                  return valStr === 'yes' || valStr === 'present' || valStr === 'worked';
                });
                newEmployees[id].attendedFullShift = anyWorked;
              }
            } 
            else if (type === 'history') {
              const dateKey = keys.find(k => {
                const lk = k.toLowerCase().replace(/[^a-z0-9]/g, '');
                return lk.includes('date') || lk.includes('assigned') || lk.includes('last') || lk.includes('work') || lk.includes('prev') || lk.includes('history') || lk.includes('time');
              });

              let parsedDate: Date | null = null;

              if (dateKey) {
                const dateVal = row[dateKey];
                if (dateVal !== undefined && dateVal !== null) {
                  if (dateVal instanceof Date) {
                    parsedDate = dateVal;
                  } else if (typeof dateVal === 'number' && dateVal > 20000) {
                    // Excel fractional date serialization
                    const utc_days = Math.floor(dateVal - 25569);
                    parsedDate = new Date(utc_days * 86400 * 1000);
                  } else {
                    const parsedStr = new Date(dateVal);
                    if (!isNaN(parsedStr.getTime())) {
                      parsedDate = parsedStr;
                    }
                  }
                }
              }

              // Advanced Heuristic Fallback: scan all cells for any date value
              if (!parsedDate) {
                for (const k of keys) {
                  if (k === idKey) continue;
                  const cellVal = row[k];
                  if (cellVal instanceof Date) {
                    parsedDate = cellVal;
                    break;
                  }
                  if (typeof cellVal === 'string' && cellVal.length >= 6) {
                    const d = new Date(cellVal);
                    if (!isNaN(d.getTime()) && d.getFullYear() >= 2020 && d.getFullYear() <= 2035) {
                      parsedDate = d;
                      break;
                    }
                  }
                  if (typeof cellVal === 'number' && cellVal > 40000 && cellVal < 60000) {
                    // Likely an Excel serial date representing 2010 - 2030 range
                    const utc_days = Math.floor(cellVal - 25569);
                    parsedDate = new Date(utc_days * 86400 * 1000);
                    break;
                  }
                }
              }

              if (parsedDate && !isNaN(parsedDate.getTime())) {
                newEmployees[id].lastSideWorkDate = parsedDate;
              }
            }
          });

          return newEmployees;
        });

        e.target.value = '';
      } catch (err) {
        console.error("Error parsing file:", err);
        alert("Error parsing file: " + (err as Error).message);
      }
    };
    reader.readAsArrayBuffer(file);
  };

  const employeeList = useMemo(() => Object.values(employees) as Employee[], [employees]);

  // Track which files have been uploaded to show relevant messages
  const hasPerformanceData = useMemo(() => employeeList.some(e => e.pickingPerformance > 0), [employeeList]);
  const hasAttendanceData = useMemo(() => employeeList.some(e => e.attendedFullShift), [employeeList]);

  // Eligibility Engine
  const eligibleEmployees = useMemo(() => {
    return employeeList
      .filter(emp => {
        const perfOk = emp.pickingPerformance > 100;
        const attOk = emp.attendedFullShift === true;
        return perfOk && attOk;
      })
      .sort((a, b) => {
        // Priority 1: Never assigned (null dates) come absolute first
        if (a.lastSideWorkDate === null && b.lastSideWorkDate === null) return 0;
        if (a.lastSideWorkDate === null) return -1;
        if (b.lastSideWorkDate === null) return 1;
        
        // Priority 2: Oldest timestamp (furthest date) first
        // Higher performance DOES NOT override this.
        return a.lastSideWorkDate.getTime() - b.lastSideWorkDate.getTime();
      });
  }, [employeeList]);

  const assignments = eligibleEmployees.slice(0, targetCount);

  // Quick State for Manual Employee Entry Modal/Form
  const [showManualForm, setShowManualForm] = useState(false);
  const [manualId, setManualId] = useState('');
  const [manualName, setManualName] = useState('');
  const [manualPerf, setManualPerf] = useState('115');
  const [manualAtt, setManualAtt] = useState('yes');
  const [manualDate, setManualDate] = useState('');

  const downloadTemplate = (templateType: 'performance' | 'attendance' | 'history') => {
    let csvContent = "";
    let fileName = "";
    
    if (templateType === 'performance') {
      csvContent = "Employee ID,Employee Name,Production Performance %\n101,Aaron Mitchell,112%\n102,Sarah Jenkins,125%\n103,Marcus Delgado,142%\n104,Elena Rostova,98%\n105,Darnell Washington,115%\n106,Chloe Blanche,105%";
      fileName = "production_performance_template.csv";
    } else if (templateType === 'attendance') {
      csvContent = "Badge Nbr,Employee Name,Attended Full Shift (Yes/No)\n101,Aaron Mitchell,Yes\n102,Sarah Jenkins,Yes\n103,Marcus Delgado,Yes\n104,Elena Rostova,Yes\n105,Darnell Washington,No\n106,Chloe Blanche,Yes";
      fileName = "gta_attendance_template.csv";
    } else if (templateType === 'history') {
      csvContent = "Employee Badge,Employee Name,Last Rotation Assigned Date\n101,Aaron Mitchell,2026-04-12\n102,Sarah Jenkins,2026-04-10\n103,Marcus Delgado,Never\n104,Elena Rostova,2026-03-15\n105,Darnell Washington,2026-02-10\n106,Chloe Blanche,2025-12-01";
      fileName = "rotation_history_template.csv";
    }
    
    const blob = new Blob([csvContent], { type: 'text/csv;charset=utf-8;' });
    const url = URL.createObjectURL(blob);
    const link = document.createElement("a");
    link.setAttribute("href", url);
    link.setAttribute("download", fileName);
    link.style.display = 'none';
    document.body.appendChild(link);
    link.click();
    document.body.removeChild(link);
  };

  const handleAddManualEmployee = (e: React.FormEvent) => {
    e.preventDefault();
    const cleanId = normalizeId(manualId);
    if (!cleanId) {
      alert("Please provide an Employee ID.");
      return;
    }
    
    const parsedPerformance = parseFloat(manualPerf) || 0;
    const cleanName = manualName.trim() || `Employee ${cleanId}`;
    const cleanAttended = manualAtt.toLowerCase() === 'yes';
    const parsedDate = manualDate ? new Date(manualDate + "T00:00:00") : null;
    
    setEmployees(prev => ({
      ...prev,
      [cleanId]: {
        id: cleanId,
        name: cleanName,
        pickingPerformance: parsedPerformance,
        attendedFullShift: cleanAttended,
        lastSideWorkDate: parsedDate
      }
    }));
    
    setManualId('');
    setManualName('');
    setManualPerf('115');
    setManualAtt('yes');
    setManualDate('');
    setShowManualForm(false);
  };

  const resetData = () => {
    if (confirm('Clear all imported data?')) {
      setEmployees({});
      setLastAssigned([]);
      setActiveTab('import');
    }
  };

  return (
    <div className="min-h-screen bg-slate-50 font-sans">
      {/* Header */}
      <header className="bg-brand-primary text-white p-6 shadow-lg">
        <div className="max-w-6xl mx-auto flex flex-col md:flex-row md:items-center justify-between gap-4">
          <div className="flex items-center gap-3">
            <div className="p-2 bg-brand-accent rounded-lg">
              <ClipboardList className="w-6 h-6" />
            </div>
            <div>
              <h1 className="text-xl font-bold tracking-tight">WH ROTATION MANAGER</h1>
              <p className="text-slate-400 text-xs font-mono uppercase tracking-widest">Eligibility & Assignment System</p>
            </div>
          </div>
          
          <div className="flex items-center gap-2">
            <button 
              onClick={resetData}
              className="px-3 py-1.5 text-xs font-medium text-slate-400 hover:text-white flex items-center gap-1 transition-colors"
            >
              <RotateCcw className="w-3.5 h-3.5" />
              Reset System
            </button>
            <div className="h-6 w-[1px] bg-slate-700 mx-2" />
            <div className="bg-slate-800 rounded-full px-4 py-1.5 flex items-center gap-2">
              <div className="w-2 h-2 rounded-full bg-brand-success animate-pulse" />
              <span className="text-xs font-mono text-slate-300">SYSTEM READY</span>
            </div>
          </div>
        </div>
      </header>

      <main className="max-w-6xl mx-auto p-6 md:p-8">
        {/* Progress Stats */}
        <div className="flex items-center justify-between mb-8">
          <div className="flex flex-col">
            <h2 className="text-sm font-bold text-slate-400 uppercase tracking-widest leading-none">Assignment Flow</h2>
            <p className="text-2xl font-bold text-slate-800 mt-1">Work Planning for {new Date().toLocaleDateString('en-US', { weekday: 'long', month: 'long', day: 'numeric' })}</p>
          </div>
          <div className="flex items-center gap-2 bg-white px-4 py-2 rounded-xl shadow-sm border border-slate-200">
            <Calendar className="w-4 h-4 text-brand-accent" />
            <span className="text-sm font-bold text-slate-600">Shift Date Active</span>
          </div>
        </div>

        <div className="grid grid-cols-1 md:grid-cols-3 gap-6 mb-8">
          <StatCard 
            icon={<Users className="w-5 h-5 text-blue-500" />}
            label="Total Pool"
            value={employeeList.length}
            subtext="Available in database"
          />
          <StatCard 
            icon={<CheckCircle2 className="w-5 h-5 text-emerald-500" />}
            label="Eligible Now"
            value={eligibleEmployees.length}
            subtext="Passed all criteria"
          />
          <StatCard 
            icon={<TrendingUp className="w-5 h-5 text-amber-500" />}
            label="Target Group"
            value={targetCount}
            subtext="Needed for today"
          />
        </div>

        {/* Navigation & Simulator/Manual Actions Controls */}
        <div className="flex flex-col md:flex-row md:items-center justify-between gap-4 mb-8">
          <div className="flex gap-1 bg-slate-200 p-1 rounded-xl w-fit">
            <button
              onClick={() => setActiveTab('import')}
              className={cn(
                "px-6 py-2 rounded-lg text-sm font-semibold transition-all",
                activeTab === 'import' ? "bg-white text-brand-primary shadow-sm" : "text-slate-600 hover:text-brand-primary"
              )}
            >
              1. Source Import
            </button>
            <button
              onClick={() => setActiveTab('results')}
              className={cn(
                "px-6 py-2 rounded-lg text-sm font-semibold transition-all",
                activeTab === 'results' ? "bg-white text-brand-primary shadow-sm" : "text-slate-600 hover:text-brand-primary"
              )}
              disabled={employeeList.length === 0}
            >
              2. Assignment Logic
            </button>
          </div>

          <div className="flex flex-wrap items-center gap-3">
            <button
              onClick={() => setShowManualForm(true)}
              className="px-4 py-2.5 bg-white border border-slate-200 text-slate-700 text-xs font-bold rounded-xl hover:bg-slate-50 hover:scale-[1.02] active:scale-[0.98] transition-all flex items-center gap-2 shadow-sm"
            >
              <Plus className="w-4 h-4 text-emerald-600" />
              Add Manual Employee
            </button>
          </div>
        </div>

        <AnimatePresence mode="wait">
          {activeTab === 'import' ? (
            <motion.div
              key="import"
              initial={{ opacity: 0, y: 10 }}
              animate={{ opacity: 1, y: 0 }}
              exit={{ opacity: 0, y: -10 }}
              className="grid grid-cols-1 md:grid-cols-3 gap-8"
            >
              {/* Import Section 1: Performance */}
              <ImportSection
                title="Production Performance"
                description="Excel sheet with employee IDs and performance % (>100% required)."
                icon={<TrendingUp className="w-8 h-8" />}
                onUpload={() => fileInputRefPerformance.current?.click()}
                isLoaded={employeeList.some(e => e.pickingPerformance > 0)}
                onDownloadTemplate={() => downloadTemplate('performance')}
              >
                <input 
                  type="file" 
                  hidden 
                  ref={fileInputRefPerformance} 
                  onChange={(e) => handleFileUpload(e, 'performance')}
                  accept=".xlsx,.xls,.csv"
                />
              </ImportSection>

              {/* Import Section 2: GTA Portal */}
              <ImportSection
                title="GTA Portal Shift Data"
                description="Export from company portal showing full shift attendance for today."
                icon={<Calendar className="w-8 h-8" />}
                onUpload={() => fileInputRefAttendance.current?.click()}
                isLoaded={employeeList.some(e => e.attendedFullShift)}
                color="blue"
                onDownloadTemplate={() => downloadTemplate('attendance')}
              >
                <input 
                  type="file" 
                  hidden 
                  ref={fileInputRefAttendance} 
                  onChange={(e) => handleFileUpload(e, 'attendance')}
                  accept=".xlsx,.xls,.csv"
                />
              </ImportSection>

              {/* Import Section 3: History */}
              <ImportSection
                title="Rotation History"
                description="Primary tracking sheet for rotation history (FIFO logic)."
                icon={<History className="w-8 h-8" />}
                onUpload={() => fileInputRefHistory.current?.click()}
                isLoaded={employeeList.some(e => e.lastSideWorkDate !== null)}
                color="amber"
                onDownloadTemplate={() => downloadTemplate('history')}
              >
                <input 
                  type="file" 
                  hidden 
                  ref={fileInputRefHistory} 
                  onChange={(e) => handleFileUpload(e, 'history')}
                  accept=".xlsx,.xls,.csv"
                />
              </ImportSection>

              {/* Data Preview Table */}
              <div className="md:col-span-3 mt-8 bg-white rounded-2xl shadow-sm border border-slate-200 overflow-hidden">
                <div className="p-4 bg-slate-50 border-b border-slate-200 flex items-center justify-between">
                  <h3 className="text-sm font-bold text-slate-600 uppercase tracking-wider">Loaded Data Preview</h3>
                  <span className="text-[10px] font-mono bg-slate-200 px-2 py-1 rounded text-slate-500">
                    {employeeList.length} total entries
                  </span>
                </div>
                <div className="max-h-64 overflow-y-auto">
                  {employeeList.length > 0 ? (
                    <table className="w-full text-left border-collapse text-xs">
                      <thead className="bg-white sticky top-0 border-b border-slate-100 italic text-slate-400">
                        <tr>
                          <th className="p-3">ID</th>
                          <th className="p-3">Name</th>
                          <th className="p-3">Perf</th>
                          <th className="p-3">GTA</th>
                          <th className="p-3">Last Assigned</th>
                        </tr>
                      </thead>
                      <tbody className="divide-y divide-slate-50">
                        {employeeList.map(emp => (
                          <tr key={emp.id} className="hover:bg-slate-50">
                            <td className="p-3 font-mono font-bold text-slate-500">{emp.id}</td>
                            <td className="p-3 text-slate-700">{emp.name}</td>
                            <td className="p-3">
                              <span className={cn(
                                "px-2 py-0.5 rounded text-[10px] font-bold",
                                emp.pickingPerformance >= 100 ? "bg-emerald-100 text-emerald-700" : "bg-slate-100 text-slate-400"
                              )}>
                                {emp.pickingPerformance}%
                              </span>
                            </td>
                            <td className="p-3">
                              {emp.attendedFullShift ? (
                                <span className="text-emerald-500 font-bold">YES</span>
                              ) : (
                                <span className="text-slate-300">NO</span>
                              )}
                            </td>
                            <td className="p-3 text-slate-500">
                              {emp.lastSideWorkDate ? (
                                <span className="font-medium text-slate-700">{formatDate(emp.lastSideWorkDate)}</span>
                              ) : (
                                <span className="text-slate-300 italic">No Date Found</span>
                              )}
                            </td>
                          </tr>
                        ))}
                      </tbody>
                    </table>
                  ) : (
                    <div className="p-8 text-center text-slate-400">
                      Upload files to populate the database.
                    </div>
                  )}
                </div>
                <div className="p-3 bg-slate-100/50 border-t border-slate-200 text-[10px] text-slate-400 font-mono italic">
                  Tip: Ensure Employee IDs match across all 3 files for data to sync correctly.
                </div>
              </div>
            </motion.div>
          ) : (
            <motion.div
              key="results"
              initial={{ opacity: 0, scale: 0.98 }}
              animate={{ opacity: 1, scale: 1 }}
              exit={{ opacity: 0, scale: 0.98 }}
              className="space-y-6"
            >
              <div className="bg-white p-6 rounded-2xl shadow-sm border border-slate-200">
                <div className="flex flex-col md:flex-row md:items-center justify-between gap-6 mb-8">
                  <div>
                    <h2 className="text-xl font-bold text-slate-800">Assignment Generation</h2>
                    <p className="text-slate-500 text-sm">Calculated based on three-point eligibility engine</p>
                  </div>
                  <div className="flex items-center gap-4">
                    <div className="text-right">
                      <label className="text-[10px] font-bold text-slate-400 uppercase">Headcount Needed</label>
                      <input 
                        type="number" 
                        value={targetCount}
                        onChange={(e) => setTargetCount(Math.max(1, parseInt(e.target.value) || 0))}
                        className="block w-24 text-2xl font-bold border-none bg-slate-100 rounded-lg px-3 py-1 focus:ring-2 focus:ring-brand-accent transition-all text-center"
                      />
                    </div>
                    <button className="bg-brand-accent text-white px-6 py-3 rounded-xl font-bold shadow-lg shadow-blue-200 hover:bg-blue-600 transition-all flex items-center gap-2 group">
                      Export Roster
                      <ArrowRight className="w-4 h-4 group-hover:translate-x-1 transition-transform" />
                    </button>
                  </div>
                </div>

                <div className="overflow-hidden rounded-xl border border-slate-100">
                  <table className="w-full text-left border-collapse">
                    <thead className="bg-slate-50 border-b border-slate-100">
                      <tr>
                        <th className="p-4 text-[10px] font-bold text-slate-400 uppercase tracking-wider">Rank / Priority</th>
                        <th className="p-4 text-[10px] font-bold text-slate-400 uppercase tracking-wider">Employee</th>
                        <th className="p-4 text-[10px] font-bold text-slate-400 uppercase tracking-wider text-center">Prod. Perf.</th>
                        <th className="p-4 text-[10px] font-bold text-slate-400 uppercase tracking-wider text-center">GTA Status</th>
                        <th className="p-4 text-[10px] font-bold text-slate-400 uppercase tracking-wider">Last Assigned</th>
                      </tr>
                    </thead>
                    <tbody className="divide-y divide-slate-50">
                      {assignments.map((emp, idx) => (
                        <tr key={emp.id} className="hover:bg-slate-50/50 transition-colors">
                          <td className="p-4">
                            <span className="flex items-center justify-center w-8 h-8 rounded-lg bg-brand-primary text-white text-xs font-bold shadow-sm">
                              #{idx + 1}
                            </span>
                          </td>
                          <td className="p-4">
                            <div className="flex items-center gap-3">
                              <div className="w-8 h-8 rounded-full bg-slate-100 flex items-center justify-center text-xs font-bold text-slate-600">
                                {emp.name.charAt(0)}
                              </div>
                              <div>
                                <p className="font-semibold text-slate-800 leading-none">{emp.name}</p>
                                <p className="text-[10px] font-mono text-slate-400 mt-1 uppercase">ID: {emp.id}</p>
                              </div>
                            </div>
                          </td>
                          <td className="p-4 text-center">
                            <div className="flex flex-col items-center">
                              <span className={cn(
                                "px-2.5 py-1 rounded-full text-xs font-bold",
                                emp.pickingPerformance >= 100 ? "bg-emerald-100 text-emerald-700" : "bg-red-100 text-red-700"
                              )}>
                                {emp.pickingPerformance}%
                              </span>
                              <span className="text-[8px] text-slate-400 font-bold uppercase mt-1">Eligible</span>
                            </div>
                          </td>
                          <td className="p-4 text-center">
                            <div className="flex justify-center">
                              {emp.attendedFullShift ? (
                                <CheckCircle2 className="w-5 h-5 text-emerald-500" />
                              ) : (
                                <XCircle className="w-5 h-5 text-red-400" />
                              )}
                            </div>
                          </td>
                          <td className="p-4">
                            <div className="flex items-center gap-2 text-sm text-slate-600">
                              <Calendar className="w-4 h-4 text-slate-400" />
                              <span>{formatDate(emp.lastSideWorkDate)}</span>
                            </div>
                          </td>
                        </tr>
                      ))}
                    </tbody>
                  </table>
                </div>

                {assignments.length === 0 && (
                  <div className="bg-slate-50 border-2 border-dashed border-slate-200 rounded-xl p-12 text-center mt-6">
                    <Users className="w-12 h-12 text-slate-300 mx-auto mb-4" />
                    <p className="text-slate-500 font-medium font-sans">No eligible employees found based on current imports.</p>
                    <p className="text-slate-400 text-xs mt-1">Check performance ({'>100%'}) and attendance filters.</p>
                  </div>
                )}
              </div>

              {/* Ineligible List Preview */}
              <div className="bg-white p-6 rounded-2xl shadow-sm border border-slate-200">
                <h3 className="text-sm font-bold text-slate-400 uppercase tracking-widest mb-4">Ineligible Pool Statistics</h3>
                <div className="grid grid-cols-1 md:grid-cols-2 gap-4">
                  <div className="p-4 rounded-xl bg-red-50/50 border border-red-100 flex items-center justify-between">
                    <span className="text-sm font-medium text-red-800">Below Performance ({"<100%"})</span>
                    <span className="text-xl font-bold text-red-600">
                      {employeeList.filter(e => e.pickingPerformance < 100).length}
                    </span>
                  </div>
                  <div className="p-4 rounded-xl bg-orange-50/50 border border-orange-100 flex items-center justify-between">
                    <span className="text-sm font-medium text-orange-800">Incomplete Shift (GTA)</span>
                    <span className="text-xl font-bold text-orange-600">
                      {employeeList.filter(e => !e.attendedFullShift).length}
                    </span>
                  </div>
                </div>
              </div>
            </motion.div>
          )}
        </AnimatePresence>
      </main>

      {/* Footer Branding */}
      <footer className="mt-12 py-8 border-t border-slate-200 text-center">
        <p className="text-slate-400 text-[10px] font-mono tracking-widest uppercase">
          Warehouse Management Solutions • Terminal v2.1.0
        </p>
      </footer>

      {/* Manual Employee overlay form modal */}
      <AnimatePresence>
        {showManualForm && (
          <div className="fixed inset-0 z-50 flex items-center justify-center bg-slate-900/40 backdrop-blur-sm p-4">
            <motion.div 
              initial={{ opacity: 0, scale: 0.95 }}
              animate={{ opacity: 1, scale: 1 }}
              exit={{ opacity: 0, scale: 0.95 }}
              className="bg-white w-full max-w-md rounded-2xl shadow-xl overflow-hidden border border-slate-100 text-left"
            >
              <div className="p-6 bg-brand-primary text-white flex items-center justify-between">
                <div>
                  <h3 className="text-base font-bold text-white">Add / Override Employee</h3>
                  <p className="text-[10px] text-slate-300 font-mono tracking-widest uppercase mt-0.5 animate-pulse">Manual database injection</p>
                </div>
                <button 
                  onClick={() => setShowManualForm(false)}
                  className="p-1 rounded-lg hover:bg-white/10 text-slate-200 hover:text-white"
                >
                  <XCircle className="w-5 h-5 text-white" />
                </button>
              </div>
              
              <form onSubmit={handleAddManualEmployee} className="p-6 space-y-4">
                <div>
                  <label className="block text-xs font-bold text-slate-500 uppercase mb-1">Employee ID / Badge *</label>
                  <input 
                    type="text" 
                    required
                    placeholder="e.g. 104"
                    value={manualId}
                    onChange={(e) => setManualId(e.target.value)}
                    className="w-full px-3 py-2 border border-slate-200 rounded-lg text-sm focus:ring-2 focus:ring-brand-accent focus:border-brand-accent outline-none text-slate-800"
                  />
                </div>
                
                <div>
                  <label className="block text-xs font-bold text-slate-500 uppercase mb-1">Employee Name</label>
                  <input 
                    type="text" 
                    placeholder="e.g. Michael Jordan"
                    value={manualName}
                    onChange={(e) => setManualName(e.target.value)}
                    className="w-full px-3 py-2 border border-slate-200 rounded-lg text-sm focus:ring-2 focus:ring-brand-accent focus:border-brand-accent outline-none text-slate-800"
                  />
                </div>
                
                <div className="grid grid-cols-2 gap-4">
                  <div>
                    <label className="block text-xs font-bold text-slate-500 uppercase mb-1 font-mono">Production Rate %</label>
                    <input 
                      type="number" 
                      min="0"
                      max="300"
                      placeholder="115"
                      value={manualPerf}
                      onChange={(e) => setManualPerf(e.target.value)}
                      className="w-full px-3 py-2 border border-slate-200 rounded-lg text-sm focus:ring-2 focus:ring-brand-accent focus:border-brand-accent outline-none text-slate-800"
                    />
                  </div>
                  <div>
                    <label className="block text-xs font-bold text-slate-500 uppercase mb-1 font-mono">Attended Shift (GTA)</label>
                    <select 
                      value={manualAtt}
                      onChange={(e) => setManualAtt(e.target.value)}
                      className="w-full px-3 py-2 border border-slate-200 rounded-lg text-sm bg-white focus:ring-2 focus:ring-brand-accent focus:border-brand-accent outline-none text-slate-800"
                    >
                      <option value="yes">YES (Worked Full)</option>
                      <option value="no">NO (GTA Infraction)</option>
                    </select>
                  </div>
                </div>
                
                <div>
                  <label className="block text-xs font-bold text-slate-500 uppercase mb-1">Last Assigned Date</label>
                  <input 
                    type="date" 
                    placeholder="yyyy-mm-dd"
                    value={manualDate}
                    onChange={(e) => setManualDate(e.target.value)}
                    className="w-full px-3 py-2 border border-slate-200 rounded-lg text-sm focus:ring-2 focus:ring-brand-accent focus:border-brand-accent outline-none text-slate-800"
                  />
                  <p className="text-[10px] text-slate-400 italic mt-1">Leave empty if employee was never assigned to standard rotation.</p>
                </div>
                
                <div className="pt-4 border-t border-slate-100 flex justify-end gap-3">
                  <button 
                    type="button"
                    onClick={() => setShowManualForm(false)}
                    className="px-4 py-2 border border-slate-200 rounded-lg text-xs font-bold text-slate-500 hover:bg-slate-50"
                  >
                    Cancel
                  </button>
                  <button 
                    type="submit"
                    className="px-4 py-2 bg-brand-primary hover:bg-slate-800 text-white rounded-lg text-xs font-bold shadow-md shadow-slate-100"
                  >
                    Save Employee
                  </button>
                </div>
              </form>
            </motion.div>
          </div>
        )}
      </AnimatePresence>
    </div>
  );
}

function StatCard({ icon, label, value, subtext }: { icon: React.ReactNode, label: string, value: number, subtext: string }) {
  return (
    <div className="bg-white p-5 rounded-2xl shadow-sm border border-slate-200 flex items-center gap-5 text-left">
      <div className="p-3 bg-slate-50 rounded-xl">
        {icon}
      </div>
      <div>
        <p className="text-[10px] font-bold text-slate-400 uppercase tracking-wider">{label}</p>
        <p className="text-2xl font-bold text-slate-800 leading-tight">{value}</p>
        <p className="text-[10px] text-slate-400 font-semibold italic">{subtext}</p>
      </div>
    </div>
  );
}

interface ImportSectionProps {
  title: string;
  description: string;
  icon: React.ReactNode;
  onUpload: () => void;
  isLoaded: boolean;
  color?: 'blue' | 'emerald' | 'amber';
  children: React.ReactNode;
  onDownloadTemplate?: () => void;
}

function ImportSection({ 
  title, 
  description, 
  icon, 
  onUpload, 
  isLoaded, 
  color = 'emerald', 
  children,
  onDownloadTemplate 
}: ImportSectionProps) {
  const colors = {
    blue: "text-blue-500 bg-blue-50 border-blue-100 hover:border-blue-300",
    emerald: "text-emerald-500 bg-emerald-50 border-emerald-100 hover:border-emerald-300",
    amber: "text-amber-500 bg-amber-50 border-amber-100 hover:border-amber-300"
  };

  return (
    <div className="flex flex-col h-full text-left">
      <div className={cn(
        "bg-white p-8 rounded-3xl border-2 border-dashed transition-all flex flex-col items-center text-center h-full group",
        isLoaded ? "border-emerald-500 bg-emerald-50/30" : "border-slate-200 hover:bg-slate-50"
      )}>
        <div className={cn(
          "p-4 rounded-2xl mb-6 transition-transform group-hover:scale-110",
          colors[color].split(' ').slice(0, 2).join(' ')
        )}>
          {icon}
        </div>
        <h3 className="text-lg font-bold text-slate-800 mb-2 text-center">{title}</h3>
        <p className="text-sm text-slate-500 leading-relaxed mb-4 px-4 flex-grow text-center">
          {description}
        </p>

        {onDownloadTemplate && (
          <button 
            type="button"
            onClick={(e) => { e.stopPropagation(); onDownloadTemplate(); }}
            className="mb-6 text-xs text-brand-primary hover:text-slate-800 font-bold flex items-center justify-center gap-1.5 transition-colors bg-slate-100 px-3 py-1.5 rounded-xl border border-slate-200/50 hover:bg-slate-200"
          >
            <Download className="w-3.5 h-3.5" />
            Download blank template.csv
          </button>
        )}
        
        <button 
          onClick={onUpload}
          className={cn(
            "w-full py-4 rounded-2xl font-bold flex items-center justify-center gap-2 transition-all shadow-md cursor-pointer",
            isLoaded 
              ? "bg-emerald-500 text-white shadow-emerald-100" 
              : "bg-brand-primary text-white shadow-slate-100 hover:bg-slate-800"
          )}
        >
          {isLoaded ? <CheckCircle2 className="w-5 h-5" /> : <Upload className="w-5 h-5" />}
          {isLoaded ? "Update Source" : "Import File"}
        </button>
        
        <div className="mt-4 flex items-center gap-2 justify-center">
          <div className={cn(
            "w-2 h-2 rounded-full",
            isLoaded ? "bg-emerald-500 animate-pulse" : "bg-slate-300"
          )} />
          <span className="text-[10px] font-bold text-slate-400 tracking-widest uppercase">
            {isLoaded ? "Source Sync Active" : "Pending Connection"}
          </span>
        </div>
        {children}
      </div>
    </div>
  );
}
