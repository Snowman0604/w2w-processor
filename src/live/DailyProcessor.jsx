import React, { useState, useCallback, useMemo } from 'react';
import { RefreshCw, Copy, Upload, Calendar, AlertTriangle } from 'lucide-react';
import { AttendancePolicyEngine, shouldShowMorrisonToggle } from '../policy.js';
import { W2WParser } from '../w2wParser.js';
import { buildWoExpirationEntries, buildGoogleSheetsScript } from '../sheetsScript.js';
import { toApiDate } from './w2wClient.js';
import { timeOffToCalloffEntries } from './adapters.js';
import { fromInputDate, rangeAroundToday } from './dates.js';
import DateRange from './DateRange.jsx';
import ErrorBox from './ErrorBox.jsx';

const INFRACTION_COLORS = {
  'NS/C': 'bg-yellow-100 text-yellow-800', 'NS/LC': 'bg-orange-100 text-orange-800',
  'NS/NC': 'bg-red-100 text-red-800', 'NS/S': 'bg-green-100 text-green-800',
  'NS/LS': 'bg-amber-100 text-amber-800', 'WO': 'bg-blue-100 text-blue-800',
  'WO Host': 'bg-indigo-100 text-indigo-800', 'Prelim': 'bg-purple-100 text-purple-800'
};

// The Attendance Helper's daily flow, with call-offs read live from W2W instead of pasted.
// Pickups are still pasted: W2W's API has no trades or pickup requests.
export default function DailyProcessor({ request }) {
  const [range, setRange] = useState(() => rangeAroundToday(3, 14));
  const [timeOffRows, setTimeOffRows] = useState(null); // null until first load
  const [status, setStatus] = useState('idle'); // idle | loading | ok | error
  const [error, setError] = useState('');
  const [pickupText, setPickupText] = useState('');
  const [excluded, setExcluded] = useState(() => new Set()); // entry keys left out of the export
  const [nsCWindow, setNsCWindow] = useState(48);
  const [allowAnyDay2Days, setAllowAnyDay2Days] = useState(false);
  const [morrisonMode, setMorrisonMode] = useState(false);
  const [copied, setCopied] = useState(false);

  const load = useCallback(async () => {
    setStatus('loading');
    setError('');
    try {
      const rows = await request('timeoff', {
        start: toApiDate(fromInputDate(range.start)),
        end: toApiDate(fromInputDate(range.end))
      });
      setTimeOffRows(rows);
      setExcluded(new Set());
      setStatus('ok');
    } catch (e) {
      setError(e.message);
      setStatus('error');
    }
  }, [range, request]);

  const calloffEntries = useMemo(() => timeOffToCalloffEntries(timeOffRows || []), [timeOffRows]);
  const unreadable = (timeOffRows || []).length - calloffEntries.length;

  const pickupEntries = useMemo(
    () => (pickupText.trim() ? W2WParser.parsePickupPage(pickupText) : []).map((e, i) => ({ ...e, key: `pickup:${i}`, notes: [] })),
    [pickupText]
  );

  const showMorrisonToggle = useMemo(() => shouldShowMorrisonToggle(calloffEntries), [calloffEntries]);

  const processed = useMemo(() => {
    return [...calloffEntries, ...pickupEntries]
      .map(entry => {
        const infraction = AttendancePolicyEngine.determineInfractionType(entry, { nsCWindow, allowAnyDay2Days, morrisonMode });
        return { ...entry, infraction: infraction.type, reason: infraction.reason, points: infraction.points, isCancelled: false };
      })
      .sort((a, b) => a.shiftDate - b.shiftDate);
  }, [calloffEntries, pickupEntries, nsCWindow, allowAnyDay2Days, morrisonMode]);

  const included = useMemo(() => processed.filter(e => !excluded.has(e.key)), [processed, excluded]);
  const script = useMemo(() => buildGoogleSheetsScript(included, buildWoExpirationEntries(included)), [included]);

  const toggle = (key) => setExcluded(prev => {
    const next = new Set(prev);
    if (next.has(key)) next.delete(key); else next.add(key);
    return next;
  });

  const copyScript = async () => {
    try { await navigator.clipboard.writeText(script); setCopied(true); setTimeout(() => setCopied(false), 2000); }
    catch (e) { console.error(e); }
  };

  return (
    <div className="space-y-4">
      <div className="bg-white rounded-xl shadow-lg p-4 flex flex-wrap gap-4 items-center">
        <label className="flex items-center gap-2 text-sm">
          NS-C: <input type="range" min={12} max={72} value={nsCWindow} onChange={e => setNsCWindow(+e.target.value)} className="w-20" />
          <span className="text-blue-600 font-semibold w-8">{nsCWindow}h</span>
        </label>
        <label className="flex items-center gap-2 text-sm">
          <input type="checkbox" checked={allowAnyDay2Days} onChange={e => setAllowAnyDay2Days(e.target.checked)} />
          Allow all call-offs to be made up within 2 days
        </label>
        {showMorrisonToggle && (
          <label className="flex items-center gap-2 text-sm" title="Turns off prelim excusals for shifts before 11/30/2026 - prelim/exam call-offs are recorded as NS/C. Prelims on later shifts always count.">
            <input type="checkbox" checked={morrisonMode} onChange={e => setMorrisonMode(e.target.checked)} />
            Morrison Toggle (prelims count as NS/C)
          </label>
        )}
      </div>

      <div className="grid md:grid-cols-2 gap-4">
        <div className="bg-white rounded-xl shadow-lg p-6">
          <h2 className="font-semibold text-slate-800 mb-1 flex items-center gap-2"><Calendar size={18} className="text-orange-600"/> Calloffs <span className="text-xs font-normal text-green-700 bg-green-50 px-2 py-0.5 rounded-full">live from W2W</span></h2>
          <p className="text-sm text-slate-500 mb-4">Loads <strong>approved</strong> time off with a shift date in this range. Approve requests in W2W first; pending ones are not available to the API.</p>
          <div className="flex flex-wrap gap-4 items-end">
            <DateRange range={range} onChange={setRange}/>
            <button onClick={load} disabled={status === 'loading' || !range.start || !range.end}
              className="flex items-center gap-2 px-6 py-2 bg-blue-600 hover:bg-blue-700 disabled:bg-slate-300 text-white font-semibold rounded-lg">
              <RefreshCw size={16} className={status === 'loading' ? 'animate-spin' : ''}/> {status === 'loading' ? 'Loading…' : 'Load call-offs'}
            </button>
          </div>
          {status === 'ok' && (
            <p className="text-sm text-green-700 mt-3">
              Loaded {calloffEntries.length} call-off{calloffEntries.length !== 1 ? 's' : ''}.
              {unreadable > 0 && <span className="text-amber-700"> {unreadable} row{unreadable !== 1 ? 's' : ''} skipped (no readable name or date).</span>}
            </p>
          )}
          {status === 'error' && <ErrorBox message={error}/>}
        </div>

        <div className="bg-white rounded-xl shadow-lg p-6">
          <h2 className="font-semibold text-slate-800 mb-1 flex items-center gap-2"><Upload size={18} className="text-blue-600"/> Pickups <span className="text-xs font-normal text-slate-500 bg-slate-100 px-2 py-0.5 rounded-full">still pasted</span></h2>
          <p className="text-sm text-slate-500 mb-3">W2W's API has no trades, so paste Trades Awaiting Approval as before.</p>
          <textarea value={pickupText} onChange={e => setPickupText(e.target.value)} placeholder="Paste Trades Awaiting Approval..." className="w-full h-28 p-3 border rounded-lg font-mono text-sm"/>
          {pickupText.trim() && <p className="text-sm text-slate-500 mt-1">{pickupEntries.length} pickup{pickupEntries.length !== 1 ? 's' : ''} found.</p>}
        </div>
      </div>

      <div className="bg-white rounded-xl shadow-lg p-6">
        <div className="flex justify-between items-center mb-1 flex-wrap gap-2">
          <h2 className="font-semibold">Results ({included.length} of {processed.length} included)</h2>
          <span className="text-sm">Net: {included.reduce((s, e) => s + e.points, 0)} pts</span>
        </div>
        <p className="text-sm text-slate-500 mb-4">Untick anything that should not be logged (shift swaps, award days, free call-off slips). Only ticked rows go into the script.</p>
        {processed.length === 0 ? <p className="text-slate-400 text-center py-12">Load call-offs or paste pickups first</p> : (
          <div className="overflow-x-auto">
            <table className="w-full text-sm">
              <thead><tr className="border-b">
                <th className="py-2 px-3 w-8"><span className="sr-only">Include</span></th>
                <th className="text-left py-2 px-3">Employee</th><th className="text-left py-2 px-3">Date</th>
                <th className="text-left py-2 px-3">Shift</th><th className="text-left py-2 px-3">Comment</th>
                <th className="text-left py-2 px-3">Type</th><th className="text-left py-2 px-3">Pts</th>
              </tr></thead>
              <tbody>
                {processed.map(e => {
                  const on = !excluded.has(e.key);
                  return (
                    <tr key={e.key} className={`border-b align-top ${on ? 'hover:bg-slate-50' : 'opacity-40'}`}>
                      <td className="py-2 px-3"><input type="checkbox" checked={on} onChange={() => toggle(e.key)} aria-label={`Include ${e.name}`}/></td>
                      <td className="py-2 px-3 font-medium whitespace-nowrap">{e.name}</td>
                      <td className="py-2 px-3 whitespace-nowrap">{e.shiftDate.toLocaleDateString('en-US', { weekday: 'short', month: 'short', day: 'numeric' })}</td>
                      <td className="py-2 px-3 whitespace-nowrap">{e.shiftTime}</td>
                      <td className="py-2 px-3 max-w-xs">
                        <div className="break-words">{e.comment}</div>
                        {e.notes.map(note => (
                          <div key={note} className="flex items-start gap-1 text-xs text-amber-700 mt-1"><AlertTriangle size={12} className="shrink-0 mt-0.5"/> {note}</div>
                        ))}
                      </td>
                      <td className="py-2 px-3"><span title={e.reason} className={`px-2 py-0.5 rounded-full text-xs font-semibold whitespace-nowrap ${INFRACTION_COLORS[e.infraction] || 'bg-gray-100 text-gray-800'}`}>{e.infraction}</span></td>
                      <td className="py-2 px-3"><span className={e.points > 0 ? 'text-red-600' : e.points < 0 ? 'text-green-600' : ''}>{e.points > 0 ? '+' : ''}{e.points}</span></td>
                    </tr>
                  );
                })}
              </tbody>
            </table>
          </div>
        )}
      </div>

      <div className="bg-white rounded-xl shadow-lg p-6">
        <div className="flex justify-between items-center mb-4">
          <h2 className="font-semibold">Google Sheets Script</h2>
          <button onClick={copyScript} disabled={included.length === 0} className="flex items-center gap-2 px-4 py-2 bg-green-600 hover:bg-green-700 disabled:bg-slate-300 text-white rounded-lg">
            <Copy size={16}/> {copied ? 'Copied!' : 'Copy'}
          </button>
        </div>
        <pre className="bg-slate-900 text-green-400 p-4 rounded-lg text-xs overflow-auto max-h-72 font-mono">{included.length > 0 ? script : '// Load call-offs or paste pickups first'}</pre>
      </div>
    </div>
  );
}
