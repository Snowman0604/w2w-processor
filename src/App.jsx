import React, { useState, useCallback, useMemo } from 'react';
import { Calendar, Copy, Mail, Thermometer, AlertTriangle, CheckCircle2, Check, ChevronDown, ChevronRight } from 'lucide-react';
import { AttendancePolicyEngine, WOPolicy, parseDate, scoreInfractions, shouldShowMorrisonToggle } from './policy.js';
import { W2WParser } from './w2wParser.js';
import { buildWoExpirationEntries, buildGoogleSheetsScript } from './sheetsScript.js';

// Sheet Parser for Email Generation
const SheetParser = {
  parseNSCLog(text) {
    const lines = text.trim().split('\n');
    if (lines.length < 2) return { dates: [], employees: {} };

    const headerParts = lines[0].split('\t');
    // Remove BOM from first cell if present
    if (headerParts[0]) {
      headerParts[0] = headerParts[0].replace(/^\ufeff/, '');
    }
    // Check if first column is a date (NS-C Log starts with dates, no "Name" header)
    const firstCell = headerParts[0]?.trim();
    const isFirstCellDate = firstCell && /^\d{1,2}\/\d{1,2}\/\d{4}/.test(firstCell);

    // If first cell is a date, use all headers; otherwise skip the name header column
    const dates = (isFirstCellDate ? headerParts : headerParts.slice(1))
      .map(d => d.trim())
      .filter(d => d);

    const employees = {};

    for (let i = 1; i < lines.length; i++) {
      const parts = lines[i].split('\t');
      const name = parts[0]?.trim();
      if (!name) continue;

      employees[name] = { name, infractions: [], woDates: [] };

      for (let j = 1; j < parts.length && j - 1 < dates.length; j++) {
        const value = parts[j]?.trim();
        if (value && ['NS/C', 'NS/LC', 'NS/NC', 'NS/S', 'NS/LS'].includes(value)) {
          employees[name].infractions.push({ date: dates[j - 1], type: value });
        }
        // Also extract WO dates from NS-C Log for matching
        if (value && (value === 'WO' || value === 'WO Host')) {
          employees[name].woDates.push({ date: dates[j - 1], type: value });
        }
      }
    }

    return { dates, employees };
  },
  
  parseInfractionList(text) {
    const lines = text.trim().split('\n');
    if (lines.length < 2) return {};
    
    const employees = {};
    
    for (let i = 1; i < lines.length; i++) {
      const parts = lines[i].split('\t');
      const name = parts[0]?.trim();
      if (!name || name === 'a') continue;
      
      employees[name] = {
        name,
        nsc: parseInt(parts[1]) || 0,
        nslc: parseInt(parts[2]) || 0,
        nsnc: parseInt(parts[3]) || 0,
        nss: parseInt(parts[4]) || 0,
        nsls: parseInt(parts[5]) || 0,
        late: parseFloat(parts[6]) || 0,
        wo: parseInt(parts[7]) || 0,
        woHost: parseInt(parts[8]) || 0,
        coupon: parseInt(parts[9]) || 0,
        prelim: parseInt(parts[10]) || 0,
        break: parseInt(parts[11]) || 0,
        total: parseInt(parts[12]) || 0
      };
    }
    
    return employees;
  },
  
  parseWOExpiration(text) {
    const lines = text.trim().split('\n');
    const fullShifts = [];
    const partialShifts = [];
    
    for (let i = 0; i < lines.length; i++) {
      const parts = lines[i].split('\t');
      
      if (parts[0]?.toLowerCase().includes('name') || 
          parts[0]?.toLowerCase().includes('full') ||
          parts[0]?.toLowerCase().includes('partial')) continue;
      
      const fullName = parts[0]?.trim();
      const fullWODate = parts[1]?.trim();
      
      if (fullName && fullWODate) {
        fullShifts.push({ name: fullName, woDate: fullWODate });
      }
      
      const partialName = parts[6]?.trim();
      const partialWODate = parts[7]?.trim();
      
      if (partialName && partialWODate) {
        partialShifts.push({ name: partialName, woDate: partialWODate });
      }
    }
    
    return { fullShifts, partialShifts };
  }
};

// Normalization Helper for matching names across different sheets
const normalizeName = (name) => {
  if (!name) return '';
  // Remove trailing tags like (HOST) or (STU)
  let clean = name.replace(/\s*\([^)]*\)\s*/g, '').toLowerCase().trim();
  // Handle "Surname, First" -> "First Surname"
  if (clean.includes(',')) {
    const parts = clean.split(',').map(s => s.trim());
    return `${parts[1]} ${parts[0]}`;
  }
  return clean;
};

function formatDateShort(dateStr) {
  if (!dateStr) return '';
  const d = parseDate(dateStr);
  if (!d) return dateStr;
  const days = ['Sun', 'Mon', 'Tue', 'Wed', 'Thu', 'Fri', 'Sat'];
  return `${d.getMonth()+1}/${d.getDate()}/${d.getFullYear()} ${days[d.getDay()]}`;
}

function getFirstName(fullName) {
  if (!fullName) return '';
  const parts = fullName.split(',');
  return parts.length >= 2 ? parts[1].trim().split(' ')[0] : fullName.split(' ')[0];
}

function getInfractionDisplayName(type) {
  return { 'NS/C': 'No Show/Call', 'NS/LC': 'No Show/Late Call', 'NS/NC': 'No Show/No Call', 
           'NS/S': 'Sick Call (excused)', 'NS/LS': 'Late Sick Call' }[type] || type;
}

const SICK_TYPES = ['NS/S', 'NS/LS'];
const SICK_WINDOW_DAYS = 14;
const SICK_CALLOFF_THRESHOLD = 3;

// Finds everyone with sick call-offs and flags anyone with 3+ inside any 14-day window
function analyzeSickLeave(nscLog, sickTypes) {
  const DAY_MS = 1000 * 60 * 60 * 24;
  const results = [];

  Object.values(nscLog.employees).forEach(emp => {
    const calloffs = emp.infractions
      .filter(inf => sickTypes.includes(inf.type))
      .map(inf => {
        const d = parseDate(inf.date);
        if (d) d.setHours(0, 0, 0, 0);
        return { ...inf, parsed: d };
      })
      .filter(inf => inf.parsed)
      .sort((a, b) => a.parsed - b.parsed);
    if (calloffs.length === 0) return;

    // Slide over sorted dates: first and last of N consecutive call-offs fall in the same 14-day span
    const flaggedIdx = new Set();
    const windows = [];
    const n = SICK_CALLOFF_THRESHOLD;
    for (let i = 0; i + n - 1 < calloffs.length; i++) {
      const spanDays = Math.round((calloffs[i + n - 1].parsed - calloffs[i].parsed) / DAY_MS);
      if (spanDays < SICK_WINDOW_DAYS) {
        for (let k = i; k < i + n; k++) flaggedIdx.add(k);
        windows.push({ start: calloffs[i].date, end: calloffs[i + n - 1].date });
      }
    }

    results.push({
      name: emp.name,
      calloffs: calloffs.map((c, i) => ({ date: c.date, type: c.type, inWindow: flaggedIdx.has(i) })),
      windows,
      flagged: windows.length > 0
    });
  });

  // Flagged employees first, then alphabetical
  results.sort((a, b) => (b.flagged - a.flagged) || a.name.localeCompare(b.name));
  return results;
}

const TABS = [
  { id: 'daily', label: 'Daily: Call-offs & Pickups', Icon: Calendar },
  { id: 'emails', label: 'Weekly: Point Emails', Icon: Mail },
  { id: 'sick', label: 'Sick Leave', Icon: Thermometer }
];

const INFRACTION_ORDER = ['NS/C', 'NS/LC', 'NS/NC', 'NS/S', 'NS/LS', 'Prelim', 'WO', 'WO Host'];

// Rows in a pasted sheet, not counting the header
const rowCount = (text) => Math.max(0, text.trim().split('\n').length - 1);

function Step({ number, title, hint, aside, children }) {
  return (
    <section className="bg-white rounded-xl shadow-lg p-6">
      <div className="flex items-start justify-between gap-4 flex-wrap mb-4">
        <div className="flex items-start gap-3">
          <span className="shrink-0 w-7 h-7 rounded-full bg-blue-600 text-white text-sm font-bold flex items-center justify-center">{number}</span>
          <div>
            <h2 className="font-semibold text-slate-800">{title}</h2>
            {hint && <p className="text-sm text-slate-500">{hint}</p>}
          </div>
        </div>
        {aside}
      </div>
      {children}
    </section>
  );
}

function PasteBox({ label, value, onChange, placeholder, status, height = 'h-40' }) {
  return (
    <div>
      <div className="flex items-center justify-between gap-2 mb-1 text-sm">
        <span className="font-medium text-slate-700">{label}</span>
        <span className="flex items-center gap-3">
          {value.trim() && status}
          {value && <button onClick={() => onChange('')} className="text-xs text-slate-400 hover:text-slate-700 underline">Clear</button>}
        </span>
      </div>
      <textarea value={value} onChange={e => onChange(e.target.value)} placeholder={placeholder} aria-label={label}
        className={`w-full ${height} p-3 border rounded-lg font-mono text-xs`}/>
    </div>
  );
}

function Found({ count, noun }) {
  return count > 0
    ? <span className="text-xs text-green-700 flex items-center gap-1"><CheckCircle2 size={14}/> {count} {noun}{count !== 1 ? 's' : ''}</span>
    : <span className="text-xs text-amber-700 flex items-center gap-1"><AlertTriangle size={14}/> nothing recognized</span>;
}

// Name list on the left, email preview on the right; copied names get a tick
function EmailPicker({ items, selected, onSelect, badge, done, emailText, onCopy, copySuccess }) {
  return (
    <div className="border rounded-lg overflow-hidden flex flex-col md:flex-row md:h-96">
      <div className="md:w-1/3 border-b md:border-b-0 md:border-r overflow-y-auto max-h-60 md:max-h-none min-w-0">
        {items.map(item => (
          <button key={item.name} onClick={() => onSelect(item.name)}
            className={`w-full text-left px-4 py-3 border-b flex justify-between items-center gap-2 hover:bg-slate-50 ${selected?.name === item.name ? 'bg-blue-50 border-l-4 border-l-blue-600' : ''}`}>
            <span className="font-medium truncate flex items-center gap-1">
              {done.has(item.name) && <Check size={14} className="text-green-600 shrink-0" aria-label="copied"/>}
              {item.name}
            </span>
            {badge(item)}
          </button>
        ))}
      </div>
      <div className="md:w-2/3 flex flex-col min-w-0">
        <div className="bg-slate-100 px-4 py-2 text-sm border-b flex justify-between items-center gap-2 shrink-0">
          <span className="font-semibold">Email preview</span>
          {selected && (
            <div className="flex gap-2">
              <button onClick={() => onCopy(false)} className="flex items-center gap-1 px-3 py-1 bg-white border hover:bg-slate-50 text-xs rounded">
                <Copy size={12}/> {copySuccess === 'copy' ? 'Copied!' : 'Copy'}
              </button>
              <button onClick={() => onCopy(true)} className="flex items-center gap-1 px-3 py-1 bg-blue-600 hover:bg-blue-700 text-white text-xs rounded">
                <Copy size={12}/> {copySuccess === 'copy-next' ? 'Copied!' : 'Copy & next'}
              </button>
            </div>
          )}
        </div>
        <div className="flex-1 overflow-y-auto p-4">
          {selected ? <pre className="whitespace-pre-wrap font-sans text-sm leading-relaxed">{emailText}</pre> : <p className="text-slate-400 text-center py-8">Select an employee</p>}
        </div>
      </div>
    </div>
  );
}

export default function W2WAttendanceProcessor() {
  const [pickupText, setPickupText] = useState('');
  const [calloffText, setCalloffText] = useState('');
  const [activeTab, setActiveTab] = useState('daily');
  const [showScript, setShowScript] = useState(false);
  const [copySuccess, setCopySuccess] = useState('');
  const [managerName, setManagerName] = useState('MANAGER');
  const [nsCWindow, setNsCWindow] = useState(48);
  const [allowAnyDay2Days, setAllowAnyDay2Days] = useState(false);
  const [morrisonMode, setMorrisonMode] = useState(false);
  const showMorrisonToggle = useMemo(
    () => shouldShowMorrisonToggle(calloffText.trim() ? W2WParser.parseCalloffPage(calloffText) : []),
    [calloffText]
  );

  const [nscLogText, setNscLogText] = useState('');
  const [infractionListText, setInfractionListText] = useState('');
  const [woExpirationText, setWoExpirationText] = useState('');
  const [emailData, setEmailData] = useState([]);
  const [rawEmailData, setRawEmailData] = useState([]);
  const [showRawData, setShowRawData] = useState(false);
  const [selectedEmployee, setSelectedEmployee] = useState(null);
  const [includeLateSick, setIncludeLateSick] = useState(true);
  const [sickFlaggedOnly, setSickFlaggedOnly] = useState(false);

  const sickLeaveData = useMemo(() => {
    if (!nscLogText.trim()) return [];
    const types = includeLateSick ? SICK_TYPES : ['NS/S'];
    return analyzeSickLeave(SheetParser.parseNSCLog(nscLogText), types);
  }, [nscLogText, includeLateSick]);

  const [selectedSickEmployee, setSelectedSickEmployee] = useState(null);
  const flaggedSickEmployees = sickLeaveData.filter(e => e.flagged);
  const selectedSickData = flaggedSickEmployees.find(e => e.name === selectedSickEmployee) || flaggedSickEmployees[0];

  // Results update as soon as anything is pasted or a rule changes
  const processedEntries = useMemo(() => {
    const allEntries = [];
    if (pickupText.trim()) allEntries.push(...W2WParser.parsePickupPage(pickupText));
    if (calloffText.trim()) allEntries.push(...W2WParser.parseCalloffPage(calloffText));

    const processed = allEntries.map((entry, idx) => {
      const infraction = AttendancePolicyEngine.determineInfractionType(entry, { nsCWindow, allowAnyDay2Days, morrisonMode });
      return { ...entry, id: idx, infraction: infraction.type, reason: infraction.reason,
               points: infraction.points, isCancelled: false };
    });

    processed.sort((a, b) => a.shiftDate - b.shiftDate);
    return processed;
  }, [pickupText, calloffText, nsCWindow, allowAnyDay2Days, morrisonMode]);

  const pickupCount = processedEntries.filter(e => e.isPickup).length;
  const calloffCount = processedEntries.length - pickupCount;
  const typeCounts = INFRACTION_ORDER
    .map(type => ({ type, count: processedEntries.filter(e => e.infraction === type).length }))
    .filter(t => t.count > 0);
  const processEmailSheets = useCallback(() => {
    const nscLog = SheetParser.parseNSCLog(nscLogText);
    const infractionList = SheetParser.parseInfractionList(infractionListText);
    const woExpiration = SheetParser.parseWOExpiration(woExpirationText);

    // Create normalized lookups to handle name variations.
    // Each WO is { woDate, isHost } so WOPolicy can apply the host cap.
    const normalizedWos = {};
    const addWo = (norm, wo) => {
      if (!normalizedWos[norm]) normalizedWos[norm] = [];
      normalizedWos[norm].push(wo);
    };
    const dayKey = (dateStr) => {
      const d = parseDate(dateStr);
      return d ? d.setHours(0, 0, 0, 0) : null;
    };
    // Every WO Expiration date per person, so the same shift in the NS-C Log isn't counted twice
    const sheetWoDays = {};
    const noteSheetDay = (norm, dateStr) => {
      if (!sheetWoDays[norm]) sheetWoDays[norm] = new Set();
      sheetWoDays[norm].add(dayKey(dateStr));
    };

    // Full shifts from WO Expiration; "(HOST)" marks a full host shift
    woExpiration.fullShifts.forEach(wo => {
      const norm = normalizeName(wo.name);
      noteSheetDay(norm, wo.woDate);
      addWo(norm, { woDate: wo.woDate, isHost: /\(host\)/i.test(wo.name) });
    });

    // Partial (half) host shifts only count once paired
    const halvesByName = {};
    woExpiration.partialShifts.forEach(wo => {
      const norm = normalizeName(wo.name);
      noteSheetDay(norm, wo.woDate);
      if (!halvesByName[norm]) halvesByName[norm] = [];
      halvesByName[norm].push(wo.woDate);
    });
    Object.entries(halvesByName).forEach(([norm, dates]) => {
      WOPolicy.pairHalves(dates).forEach(woDate => addWo(norm, { woDate, isHost: true }));
    });

    const normalizedNscLog = {};
    Object.keys(nscLog.employees).forEach(n => {
      const norm = normalizeName(n);
      normalizedNscLog[norm] = nscLog.employees[n];
      // Also add WO dates from NS-C Log (may not be in WO Expiration sheet); 'WO Host' there is a full host shift
      (nscLog.employees[n].woDates || []).forEach(wo => {
        const key = dayKey(wo.date);
        if (key === null || sheetWoDays[norm]?.has(key)) return;
        addWo(norm, { woDate: wo.date, isHost: wo.type === 'WO Host' });
      });
    });

    const employeeEmails = [];
    const allEmployeePoints = [];

    Object.keys(infractionList).forEach(rawName => {
      const normName = normalizeName(rawName);
      const infData = infractionList[rawName];
      const nscData = normalizedNscLog[normName];
      // Oldest first, so the earliest WOs are matched (and count toward the host cap) first
      const availableWos = [...(normalizedWos[normName] || [])]
        .sort((a, b) => parseDate(a.woDate) - parseDate(b.woDate));

      // Compute potential infraction points from counts only (before WO deductions).
      // We can't rely on infData.total because the sheet may have deducted WOs that
      // were actually outside the 14-day make-up window.
      const potentialRawPoints = infData.nsc * 1 + infData.nslc * 2 + infData.nsnc * 3 + infData.nsls * 1;
      if (potentialRawPoints <= 0) {
        allEmployeePoints.push({ name: rawName, totalPoints: potentialRawPoints });
        return;
      }

      const infractions = nscData?.infractions || [];

      // Count infractions from NS-C Log by type
      const logCounts = { nsc: 0, nslc: 0, nsnc: 0, nss: 0, nsls: 0 };
      infractions.forEach(inf => {
        if (inf.type === 'NS/C') logCounts.nsc++;
        else if (inf.type === 'NS/LC') logCounts.nslc++;
        else if (inf.type === 'NS/NC') logCounts.nsnc++;
        else if (inf.type === 'NS/S') logCounts.nss++;
        else if (inf.type === 'NS/LS') logCounts.nsls++;
      });

      // Calculate how many infractions are missing from NS-C Log (historical data)
      const missingCounts = {
        nsc: Math.max(0, infData.nsc - logCounts.nsc),
        nslc: Math.max(0, infData.nslc - logCounts.nslc),
        nsnc: Math.max(0, infData.nsnc - logCounts.nsnc),
        nss: Math.max(0, infData.nss - logCounts.nss),
        nsls: Math.max(0, infData.nsls - logCounts.nsls)
      };

      const allInfractions = scoreInfractions(infractions, missingCounts, availableWos);

      // Compute the actual total after date-based WO matching.
      // This may differ from infData.total when WOs were outside the 14-day window.
      const computedTotal = allInfractions.reduce((sum, inf) => sum + inf.points, 0);
      allEmployeePoints.push({ name: rawName, totalPoints: computedTotal });
      if (computedTotal <= 0) return;

      employeeEmails.push({
        name: rawName, firstName: getFirstName(rawName), totalPoints: computedTotal,
        infractions: allInfractions, counts: infData
      });
    });

    employeeEmails.sort((a, b) => a.name.localeCompare(b.name));
    allEmployeePoints.sort((a, b) => a.name.localeCompare(b.name));
    setEmailData(employeeEmails);
    setRawEmailData(allEmployeePoints);
    if (employeeEmails.length > 0) setSelectedEmployee(employeeEmails[0].name);
  }, [nscLogText, infractionListText, woExpirationText]);

  const generateEmail = useCallback((employee) => {
    if (!employee) return '';

    const lines = [
      `Hi ${employee.firstName},`,
      '',
      `This is a reminder that you have accumulated ${employee.totalPoints} infraction point${employee.totalPoints !== 1 ? 's' : ''} so far.`,
      '',
      'This includes:',
      ''
    ];

    employee.infractions.forEach(inf => {
      if (inf.points === 0) return; // Skip 0-point infractions
      if (inf.hasDate) {
        lines.push(`    ${inf.points}: ${formatDateShort(inf.date)} : ${getInfractionDisplayName(inf.type)}${inf.status}`);
      } else {
        // Historical infraction without date from NS-C Log
        lines.push(`    ${inf.points}: ${getInfractionDisplayName(inf.type)}${inf.status}`);
      }
    });

    lines.push('', 'Please note that you have 2 weeks after the call-off date to make up your call-off shifts. Let us know if you need an extension.');
    lines.push('', 'To be in good standing is to have at most 3 infraction points. Please also let us know if we make any mistakes or if you have any questions.');
    lines.push('', 'Thank you,', managerName);
    lines.push('', 'Note: This email was generated using an alpha version of our attendance tracking software. If you notice any mistakes or discrepancies, please let us know by replying to this email.');

    return lines.join('\n');
  }, [managerName]);

  const generateSickEmail = useCallback((employee) => {
    if (!employee) return '';

    const lines = [
      `Hi ${getFirstName(employee.name)},`,
      '',
      'Our records show that you have called off sick for at least two weeks and have not worked a shift during that time. Your sick call-offs were on:',
      ''
    ];
    employee.calloffs.filter(c => c.inWindow).forEach(c => lines.push(`    ${formatDateShort(c.date)}`));

    lines.push('', 'Under the handbook policy, we require a medical release note from your doctor before we can add you back to the schedule. We are concerned about your health, and unfortunately we will have to remove you from the schedule until you provide the required documentation. We will place you back on the schedule once we receive it.');
    lines.push('', 'Please let us know if you have any questions or if we have made a mistake.');
    lines.push('', 'Thank you,', managerName);

    return lines.join('\n');
  }, [managerName]);

  const woExpirationEntries = useMemo(() => buildWoExpirationEntries(processedEntries), [processedEntries]);

  const generateGoogleSheetsScript = () => buildGoogleSheetsScript(processedEntries, woExpirationEntries);

  const copyToClipboard = async (text, label) => {
    try { await navigator.clipboard.writeText(text); setCopySuccess(label); setTimeout(() => setCopySuccess(''), 2000); return true; }
    catch (e) { console.error(e); return false; }
  };

  const [copiedEmails, setCopiedEmails] = useState(() => new Set());
  const [copiedSickEmails, setCopiedSickEmails] = useState(() => new Set());
  const [emailsGenerated, setEmailsGenerated] = useState(false);

  const generateEmails = () => {
    processEmailSheets();
    setCopiedEmails(new Set());
    setEmailsGenerated(true);
  };

  // Copies one person's email, ticks them off, and with advance moves on to the next name
  const copyEmailFor = async ({ list, person, text, advance, markDone, select }) => {
    if (!person || !(await copyToClipboard(text, advance ? 'copy-next' : 'copy'))) return;
    markDone(prev => new Set(prev).add(person.name));
    const next = list[list.findIndex(p => p.name === person.name) + 1];
    if (advance && next) select(next.name);
  };

  const getInfractionColor = (type) => {
    return { 'NS/C': 'bg-yellow-100 text-yellow-800', 'NS/LC': 'bg-orange-100 text-orange-800',
             'NS/NC': 'bg-red-100 text-red-800', 'NS/S': 'bg-green-100 text-green-800',
             'NS/LS': 'bg-amber-100 text-amber-800', 'WO': 'bg-blue-100 text-blue-800',
             'WO Host': 'bg-indigo-100 text-indigo-800', 'Prelim': 'bg-purple-100 text-purple-800'
           }[type] || 'bg-gray-100 text-gray-800';
  };

  const selectedEmployeeData = emailData.find(e => e.name === selectedEmployee);
  const netPoints = processedEntries.reduce((s, e) => s + e.points, 0);

  const managerField = (
    <label className="flex items-center gap-2 text-sm">
      Sign emails as: <input type="text" value={managerName} onChange={e => setManagerName(e.target.value)} className="px-2 py-1 border rounded w-40" />
    </label>
  );

  return (
    <div className="min-h-screen bg-gradient-to-br from-slate-50 to-slate-100 p-4">
      <div className="max-w-6xl mx-auto">
        <header className="bg-white rounded-xl shadow-lg p-6 mb-4">
          <h1 className="text-2xl font-bold text-slate-800">W2W Attendance Helper</h1>
          <p className="text-slate-500 mt-1">Daily: turn W2W call-offs and pickups into a Google Sheets update. Weekly: write point and sick-leave emails.</p>
        </header>

        <nav className="grid grid-cols-1 sm:grid-cols-3 gap-2 mb-4">
          {TABS.map(({ id, label, Icon }) => (
            <button key={id} onClick={() => setActiveTab(id)}
              className={`px-4 py-3 rounded-lg font-medium flex items-center justify-center gap-2 ${activeTab === id ? 'bg-blue-600 text-white shadow' : 'bg-white text-slate-600 hover:bg-slate-50'}`}>
              <Icon size={16}/> {label}
            </button>
          ))}
        </nav>

        {activeTab === 'daily' && (
          <div className="space-y-4">
            <Step number={1} title="Paste from W2W" hint="On each W2W page press Ctrl+A, Ctrl+C, then paste below. Results update automatically.">
              <div className="grid md:grid-cols-2 gap-4">
                <PasteBox label="Pickups (Trades Awaiting Approval)" value={pickupText} onChange={setPickupText}
                  placeholder="Paste Trades Awaiting Approval..." status={<Found count={pickupCount} noun="pickup"/>}/>
                <PasteBox label="Call-offs (Pending Time Off)" value={calloffText} onChange={setCalloffText}
                  placeholder="Paste Pending Time Off..." status={<Found count={calloffCount} noun="call-off"/>}/>
              </div>
              <div className="mt-4 pt-4 border-t flex flex-wrap gap-x-6 gap-y-2 items-center text-sm text-slate-600">
                <span className="font-medium text-slate-700">Rules:</span>
                <label className="flex items-center gap-2" title="Call-offs with at least this much notice are NS/C; less is NS/LC">
                  NS-C notice: <input type="range" min={12} max={72} value={nsCWindow} onChange={e => setNsCWindow(+e.target.value)} className="w-20" />
                  <span className="text-blue-600 font-semibold w-8">{nsCWindow}h</span>
                </label>
                <label className="flex items-center gap-2">
                  <input type="checkbox" checked={allowAnyDay2Days} onChange={e => setAllowAnyDay2Days(e.target.checked)} />
                  Allow all call-offs to be made up within 2 days
                </label>
                {showMorrisonToggle && (
                  <label className="flex items-center gap-2" title="Turns off prelim excusals for shifts before 11/30/2026 - prelim/exam call-offs are recorded as NS/C. Prelims on later shifts always count.">
                    <input type="checkbox" checked={morrisonMode} onChange={e => setMorrisonMode(e.target.checked)} />
                    Morrison Toggle (prelims count as NS/C)
                  </label>
                )}
              </div>
            </Step>

            <Step number={2} title="Check the results" hint="Fix anything odd, then copy again."
              aside={processedEntries.length > 0 && <span className="text-sm text-slate-600">Net: <strong>{netPoints}</strong> pts</span>}>
              {processedEntries.length === 0 ? <p className="text-slate-400 text-center py-8">Paste a W2W page above to see results here</p> : (
                <>
                  <div className="flex flex-wrap gap-2 mb-4">
                    {typeCounts.map(({ type, count }) => (
                      <span key={type} title={getInfractionDisplayName(type)} className={`px-2 py-0.5 rounded-full text-xs font-semibold ${getInfractionColor(type)}`}>{type} × {count}</span>
                    ))}
                  </div>
                  <div className="overflow-x-auto">
                    <table className="w-full text-sm">
                      <thead><tr className="border-b text-slate-500"><th className="text-left py-2 px-3">Employee</th><th className="text-left py-2 px-3">Shift</th><th className="text-left py-2 px-3">Type</th><th className="text-left py-2 px-3">Pts</th><th className="text-left py-2 px-3">Why</th></tr></thead>
                      <tbody>
                        {processedEntries.map((e,i) => (
                          <tr key={i} className="border-b align-top hover:bg-slate-50">
                            <td className="py-2 px-3 font-medium whitespace-nowrap">{e.name}</td>
                            <td className="py-2 px-3 whitespace-nowrap">{e.shiftDate.toLocaleDateString('en-US',{weekday:'short',month:'short',day:'numeric'})}<div className="text-xs text-slate-400">{e.shiftTime}</div></td>
                            <td className="py-2 px-3"><span title={getInfractionDisplayName(e.infraction)} className={`px-2 py-0.5 rounded-full text-xs font-semibold whitespace-nowrap ${getInfractionColor(e.infraction)}`}>{e.infraction}</span></td>
                            <td className="py-2 px-3"><span className={e.points > 0 ? 'text-red-600' : e.points < 0 ? 'text-green-600' : ''}>{e.points > 0 ? '+' : ''}{e.points}</span></td>
                            <td className="py-2 px-3 text-xs text-slate-500">{e.reason}</td>
                          </tr>
                        ))}
                      </tbody>
                    </table>
                  </div>
                </>
              )}
            </Step>

            <Step number={3} title="Update the Google Sheet" hint="Copy the script, paste it into the sheet's Apps Script editor, and run addInfractions."
              aside={
                <button onClick={() => copyToClipboard(generateGoogleSheetsScript(), 'script')} disabled={processedEntries.length === 0}
                  className="flex items-center gap-2 px-5 py-2 bg-green-600 hover:bg-green-700 disabled:bg-slate-300 text-white font-semibold rounded-lg">
                  <Copy size={16}/> {copySuccess === 'script' ? 'Copied!' : 'Copy script'}
                </button>
              }>
              {processedEntries.length > 0 && (
                <>
                  <button onClick={() => setShowScript(s => !s)} className="text-sm text-slate-500 hover:text-slate-800 flex items-center gap-1">
                    {showScript ? <ChevronDown size={16}/> : <ChevronRight size={16}/>} {showScript ? 'Hide' : 'Show'} script
                  </button>
                  {showScript && <pre className="mt-2 bg-slate-900 text-green-400 p-4 rounded-lg text-xs overflow-auto max-h-72 font-mono">{generateGoogleSheetsScript()}</pre>}
                </>
              )}
            </Step>
          </div>
        )}

        {activeTab === 'emails' && (
          <div className="space-y-4">
            <Step number={1} title="Paste the three Google Sheets" hint="In each sheet press Ctrl+A, Ctrl+C, then paste below. The Infraction List is required.">
              <div className="grid md:grid-cols-3 gap-4 mb-4">
                <PasteBox label="NS-C Log" value={nscLogText} onChange={setNscLogText} placeholder="Paste NS-C Log..." height="h-28"
                  status={<Found count={rowCount(nscLogText)} noun="row"/>}/>
                <PasteBox label="Infraction List" value={infractionListText} onChange={setInfractionListText} placeholder="Paste Infraction List..." height="h-28"
                  status={<Found count={rowCount(infractionListText)} noun="row"/>}/>
                <PasteBox label="WO Expiration" value={woExpirationText} onChange={setWoExpirationText} placeholder="Paste WO Expiration..." height="h-28"
                  status={<Found count={rowCount(woExpirationText)} noun="row"/>}/>
              </div>
              <div className="flex flex-wrap gap-4 items-center">
                <button onClick={generateEmails} disabled={!infractionListText.trim()} className="flex items-center gap-2 px-6 py-2 bg-blue-600 hover:bg-blue-700 disabled:bg-slate-300 text-white font-semibold rounded-lg"><Mail size={18}/> {emailsGenerated ? 'Regenerate emails' : 'Generate emails'}</button>
                {managerField}
              </div>
            </Step>

            {emailsGenerated && (
              <Step number={2} title="Send the emails" hint="Pick a name, check the email, and copy it into your mail. “Copy & next” moves down the list."
                aside={emailData.length > 0 && <span className="text-sm text-slate-600">{copiedEmails.size} of {emailData.length} copied</span>}>
                {emailData.length === 0 ? <p className="text-slate-400 text-center py-8">Nobody has infraction points right now.</p> : (
                  <EmailPicker items={emailData} selected={selectedEmployeeData} onSelect={setSelectedEmployee} done={copiedEmails}
                    badge={emp => <span className={`shrink-0 text-xs px-2 py-0.5 rounded-full ${emp.totalPoints >= 4 ? 'bg-red-100 text-red-700' : emp.totalPoints >= 3 ? 'bg-orange-100 text-orange-700' : 'bg-yellow-100 text-yellow-700'}`}>{emp.totalPoints} pts</span>}
                    emailText={generateEmail(selectedEmployeeData)} copySuccess={copySuccess}
                    onCopy={advance => copyEmailFor({ list: emailData, person: selectedEmployeeData, text: generateEmail(selectedEmployeeData), advance, markDone: setCopiedEmails, select: setSelectedEmployee })}/>
                )}

                {rawEmailData.length > 0 && (
                  <div className="mt-4 border rounded-lg overflow-hidden">
                    <button onClick={() => setShowRawData(s => !s)} className="w-full flex items-center gap-1 px-4 py-2 text-sm text-slate-600 hover:bg-slate-50">
                      {showRawData ? <ChevronDown size={16}/> : <ChevronRight size={16}/>} Everyone's points ({rawEmailData.length} employees)
                    </button>
                    {showRawData && (
                      <div className="border-t px-4 py-3 grid grid-cols-2 sm:grid-cols-3 md:grid-cols-4 gap-2 max-h-60 overflow-y-auto">
                        {rawEmailData.map(emp => (
                          <div key={emp.name} className="flex justify-between items-center text-sm px-2 py-1 rounded bg-slate-50">
                            <span className="truncate mr-2">{emp.name}</span>
                            <span className={`shrink-0 font-mono font-semibold ${emp.totalPoints > 0 ? 'text-red-600' : 'text-slate-400'}`}>{emp.totalPoints}</span>
                          </div>
                        ))}
                      </div>
                    )}
                  </div>
                )}
              </Step>
            )}
          </div>
        )}

        {activeTab === 'sick' && (
          <div className="space-y-4">
            <Step number={1} title="Paste the NS-C Log" hint="The same sheet as on the Emails tab; pasting it in either place fills both.">
              <PasteBox label="NS-C Log" value={nscLogText} onChange={setNscLogText} placeholder="Paste NS-C Log..." height="h-28"
                status={<Found count={rowCount(nscLogText)} noun="row"/>}/>
              <div className="mt-3 flex flex-wrap gap-x-6 gap-y-2 items-center text-sm">
                <label className="flex items-center gap-2">
                  <input type="checkbox" checked={includeLateSick} onChange={e => setIncludeLateSick(e.target.checked)} />
                  Count late sick calls (NS/LS) too
                </label>
                <label className="flex items-center gap-2">
                  <input type="checkbox" checked={sickFlaggedOnly} onChange={e => setSickFlaggedOnly(e.target.checked)} />
                  Show flagged only
                </label>
                {managerField}
              </div>
            </Step>

            {nscLogText.trim() && (
              <Step number={2} title="Review sick call-offs" hint={`Flags anyone with ${SICK_CALLOFF_THRESHOLD}+ sick call-offs within any ${SICK_WINDOW_DAYS}-day period. Ask them for a doctor's note stating when they can return.`}
                aside={<span className="text-sm text-rose-700 font-medium">{flaggedSickEmployees.length} flagged of {sickLeaveData.length}</span>}>
                {sickLeaveData.length === 0 ? <p className="text-slate-400 text-center py-8">No sick call-offs found in the NS-C Log</p> : (
                  <div className="overflow-x-auto">
                    <table className="w-full text-sm">
                      <thead><tr className="border-b text-slate-500"><th className="text-left py-2 px-3">Employee</th><th className="text-left py-2 px-3">Count</th><th className="text-left py-2 px-3">Sick Call-off Dates</th><th className="text-left py-2 px-3">Status</th></tr></thead>
                      <tbody>
                        {sickLeaveData.filter(e => !sickFlaggedOnly || e.flagged).map(emp => (
                          <tr key={emp.name} className={`border-b align-top ${emp.flagged ? 'bg-rose-50' : 'hover:bg-slate-50'}`}>
                            <td className="py-2 px-3 font-medium">{emp.name}</td>
                            <td className="py-2 px-3">{emp.calloffs.length}</td>
                            <td className="py-2 px-3">
                              <div className="flex flex-wrap gap-1">
                                {emp.calloffs.map((c, i) => (
                                  <span key={i} title={getInfractionDisplayName(c.type)} className={`px-2 py-0.5 rounded-full text-xs font-semibold ${c.inWindow ? 'bg-rose-200 text-rose-900' : getInfractionColor(c.type)}`}>
                                    {formatDateShort(c.date)}{c.type !== 'NS/S' ? ` (${c.type})` : ''}
                                  </span>
                                ))}
                              </div>
                            </td>
                            <td className="py-2 px-3">
                              {emp.flagged ? (
                                <div>
                                  <span className="inline-flex items-center gap-1 px-2 py-0.5 rounded-full text-xs font-semibold bg-rose-600 text-white whitespace-nowrap"><AlertTriangle size={12}/> Potential 3 shifts called off in a row</span>
                                  <div className="text-xs text-slate-500 mt-1">
                                    {emp.windows.map((w, i) => <div key={i}>{formatDateShort(w.start)} – {formatDateShort(w.end)}</div>)}
                                  </div>
                                </div>
                              ) : <span className="text-slate-400 text-xs">OK</span>}
                            </td>
                          </tr>
                        ))}
                      </tbody>
                    </table>
                  </div>
                )}
              </Step>
            )}

            {flaggedSickEmployees.length > 0 && (
              <Step number={3} title="Send medical release emails" hint="“Copy & next” moves down the list."
                aside={<span className="text-sm text-slate-600">{copiedSickEmails.size} of {flaggedSickEmployees.length} copied</span>}>
                <EmailPicker items={flaggedSickEmployees} selected={selectedSickData} onSelect={setSelectedSickEmployee} done={copiedSickEmails}
                  badge={emp => <span className="shrink-0 text-xs px-2 py-0.5 rounded-full bg-rose-100 text-rose-700">{emp.calloffs.length} sick</span>}
                  emailText={generateSickEmail(selectedSickData)} copySuccess={copySuccess}
                  onCopy={advance => copyEmailFor({ list: flaggedSickEmployees, person: selectedSickData, text: generateSickEmail(selectedSickData), advance, markDone: setCopiedSickEmails, select: setSelectedSickEmployee })}/>
              </Step>
            )}
          </div>
        )}

        <div className="mt-6 text-center text-xs text-slate-400">Cornell Dining • NS/C = 1pt • NS/LC = 2pts • NS/NC = 3pts • NS/LS = 1pt • NS/S = 0pts</div>
      </div>
    </div>
  );
}
