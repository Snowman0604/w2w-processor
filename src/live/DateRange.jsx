import React from 'react';

export default function DateRange({ range, onChange }) {
  return (
    <div className="flex gap-3 items-end text-sm">
      <label className="flex flex-col gap-1">From
        <input type="date" value={range.start} onChange={e => onChange({ ...range, start: e.target.value })} className="px-2 py-1 border rounded"/>
      </label>
      <label className="flex flex-col gap-1">To
        <input type="date" value={range.end} onChange={e => onChange({ ...range, end: e.target.value })} className="px-2 py-1 border rounded"/>
      </label>
      <span className="text-xs text-slate-400 pb-2">max 31 days</span>
    </div>
  );
}
