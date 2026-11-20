import React, { useState, useCallback } from 'react';
import { RefreshCw, CheckCircle2 } from 'lucide-react';
import { toApiDate } from './w2wClient.js';
import { VIEWS } from './views.js';
import { fromInputDate, rangeAroundToday } from './dates.js';
import DateRange from './DateRange.jsx';
import ErrorBox from './ErrorBox.jsx';

// Connection test: shows what W2W returns, as-is
export default function RawData({ request }) {
  const [viewId, setViewId] = useState(VIEWS[0].id);
  const [range, setRange] = useState(() => rangeAroundToday(0, 6));
  const [status, setStatus] = useState('idle'); // idle | loading | ok | error
  const [error, setError] = useState('');
  const [result, setResult] = useState(null); // { viewId, rows, fetchedAt }

  const view = VIEWS.find(v => v.id === viewId);

  const load = useCallback(async () => {
    setStatus('loading');
    setError('');
    try {
      const params = view.dated && range.start && range.end
        ? { start: toApiDate(fromInputDate(range.start)), end: toApiDate(fromInputDate(range.end)) }
        : {};
      const rows = await request(view.resource, params);
      setResult({ viewId: view.id, rows, fetchedAt: new Date() });
      setStatus('ok');
    } catch (e) {
      setResult(null);
      setError(e.message);
      setStatus('error');
    }
  }, [view, range, request]);

  const shown = result && result.viewId === view.id ? result : null;

  return (
    <>
      <div className="bg-white rounded-xl shadow-lg p-4 mb-6 flex flex-wrap gap-4 items-end">
        <div className="flex gap-2 flex-wrap">
          {VIEWS.map(v => (
            <button key={v.id} onClick={() => setViewId(v.id)}
              className={`px-4 py-2 rounded-lg font-medium text-sm ${viewId === v.id ? 'bg-blue-600 text-white' : 'bg-slate-100 text-slate-600 hover:bg-slate-200'}`}>
              {v.label}
            </button>
          ))}
        </div>
        {view.dated && <DateRange range={range} onChange={setRange}/>}
        <button onClick={load} disabled={status === 'loading'}
          className="flex items-center gap-2 px-6 py-2 bg-blue-600 hover:bg-blue-700 disabled:bg-slate-300 text-white font-semibold rounded-lg ml-auto">
          <RefreshCw size={16} className={status === 'loading' ? 'animate-spin' : ''}/> {status === 'loading' ? 'Loading…' : 'Fetch from W2W'}
        </button>
      </div>

      {status === 'error' && <ErrorBox message={error}/>}

      {shown && (
        <div className="bg-white rounded-xl shadow-lg p-6">
          <div className="flex justify-between items-center mb-4 flex-wrap gap-2">
            <h2 className="font-semibold">{view.label} ({shown.rows.length})</h2>
            <span className="flex items-center gap-1 text-sm text-green-700"><CheckCircle2 size={16}/> Connected · fetched {shown.fetchedAt.toLocaleTimeString()}</span>
          </div>
          {shown.rows.length === 0 ? (
            <p className="text-slate-400 text-center py-12">The connection works, but W2W returned no rows for this request.</p>
          ) : (
            <div className="overflow-x-auto">
              <table className="w-full text-sm">
                <thead><tr className="border-b">{view.columns.map(c => <th key={c.header} className="text-left py-2 px-3">{c.header}</th>)}</tr></thead>
                <tbody>
                  {shown.rows.map((row, i) => (
                    <tr key={i} className="border-b hover:bg-slate-50">
                      {view.columns.map(c => <td key={c.header} className="py-2 px-3">{c.value(row) ?? ''}</td>)}
                    </tr>
                  ))}
                </tbody>
              </table>
            </div>
          )}
        </div>
      )}

      {status === 'idle' && <p className="text-slate-400 text-center py-12">Pick what to load, then press “Fetch from W2W”.</p>}
    </>
  );
}
