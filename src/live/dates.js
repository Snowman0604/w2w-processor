// Date <-> the yyyy-mm-dd strings <input type="date"> uses
export const toInputDate = d => `${d.getFullYear()}-${String(d.getMonth() + 1).padStart(2, '0')}-${String(d.getDate()).padStart(2, '0')}`;
export const fromInputDate = s => { const [y, m, d] = s.split('-').map(Number); return new Date(y, m - 1, d); };

// A range around today: daysBack before it through daysAhead after it
export function rangeAroundToday(daysBack, daysAhead) {
  const start = new Date();
  start.setDate(start.getDate() - daysBack);
  const end = new Date();
  end.setDate(end.getDate() + daysAhead);
  return { start: toInputDate(start), end: toInputDate(end) };
}
