// Builds the Google Sheets (Apps Script) export from processed entries.
// Shared by the Attendance Helper and the live API page so both write the sheets the same way.
import { WOPolicy } from './policy.js';

export function buildWoExpirationEntries(processedEntries) {
  const toEntry = e => ({ name: e.name, woDate: new Date(e.shiftDate), isCancelled: e.isCancelled });
  const { full, halves } = WOPolicy.splitHostPickups(
    processedEntries.filter(e => e.infraction === 'WO Host'),
    e => `${e.name}|${e.shiftDate.toISOString().split('T')[0]}`
  );

  const fullShifts = [
    ...processedEntries.filter(e => e.infraction === 'WO').map(toEntry),
    ...full.map(e => ({ ...toEntry(e), displayName: `${e.name} (HOST)` }))
  ].sort((a, b) => a.woDate - b.woDate);

  // halfEntries: lone door pickups, which go only to WO Expiration's partial column, never the NS-C Log
  return { fullShifts, partialDoorShifts: halves.map(toEntry), halfEntries: new Set(halves) };
}

export function buildGoogleSheetsScript(processedEntries, woExpirationEntries) {
  if (processedEntries.length === 0) return '';
  
  const entries = processedEntries.filter(e => !woExpirationEntries.halfEntries.has(e)).map(e => ({
    name: e.name, date: e.shiftDate.toISOString().split('T')[0], infraction: e.infraction, isCancelled: e.isCancelled
  }));
  
  const woExp = {
    fullShifts: woExpirationEntries.fullShifts.map(e => ({
      name: e.displayName || e.name,
      woDate: e.woDate.toISOString().split('T')[0]
    })),
    partialDoorShifts: woExpirationEntries.partialDoorShifts.map(e => ({
      name: e.name,
      woDate: e.woDate.toISOString().split('T')[0]
    }))
  };
  
  return `function addInfractions() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const logSheet = ss.getSheetByName('NS-C Log');
  const woSheet = ss.getSheetByName('WO Expiration');
  
  const entries = ${JSON.stringify(entries, null, 2)};
  const woExpiration = ${JSON.stringify(woExp, null, 2)};
  
  const headerRow = logSheet.getRange(1, 1, 1, logSheet.getLastColumn()).getValues()[0];
  const dateColumns = {};
  for (let col = 1; col < headerRow.length; col++) {
    if (headerRow[col] instanceof Date) {
      dateColumns[Utilities.formatDate(headerRow[col], Session.getScriptTimeZone(), 'yyyy-MM-dd')] = col + 1;
    }
  }
  
  const nameColumn = logSheet.getRange(2, 1, logSheet.getLastRow() - 1, 1).getValues();
  const employeeRows = {};
  nameColumn.forEach((row, i) => { if (row[0]) employeeRows[row[0].trim()] = i + 2; });
  
  const calloffTypes = ['NS/C', 'NS/LC', 'NS/NC', 'NS/S', 'NS/LS'];
  const replacedWOs = [];
  let added = 0, updated = 0, errors = [];
  // A second call-off on the same day (e.g. LUN and DIN) can't share the day's cell
  const seenCalloffDays = {}, extraCalloffs = [], movedCalloffs = [];
  entries.forEach(e => {
    const row = employeeRows[e.name], col = dateColumns[e.date];
    if (row && col) {
      const key = e.name + '|' + e.date;
      if (calloffTypes.includes(e.infraction) && key in seenCalloffDays) {
        // Only when the day-of cell was written this run, so re-running the script doesn't add it again
        if (seenCalloffDays[key]) extraCalloffs.push(e);
        return;
      }
      const cell = logSheet.getRange(row, col);
      const current = cell.getValue();
      let written = false;
      if (!current) {
        cell.setValue(e.infraction);
        added++;
        written = true;
      } else if (current !== e.infraction && (calloffTypes.includes(e.infraction) && (current === 'WO' || current === 'WO Host'))) {
        cell.setValue(e.infraction);
        updated++;
        written = true;
        replacedWOs.push({ name: e.name, date: e.date });
      }
      if (calloffTypes.includes(e.infraction)) seenCalloffDays[key] = written;
    } else {
      errors.push((row ? '' : 'Employee: ' + e.name) + (col ? '' : ' Date: ' + e.date));
    }
  });

  // Extra same-day call-offs go in the nearest blank cell: day before, day after, then two days out, and so on
  function shiftDay(dateStr, days) {
    const p = dateStr.split('-');
    const d = new Date(parseInt(p[0]), parseInt(p[1]) - 1, parseInt(p[2]) + days);
    return Utilities.formatDate(d, Session.getScriptTimeZone(), 'yyyy-MM-dd');
  }
  extraCalloffs.forEach(e => {
    const row = employeeRows[e.name];
    for (let dist = 1; dist <= 60; dist++) {
      for (const offset of [-dist, dist]) {
        const col = dateColumns[shiftDay(e.date, offset)];
        if (!col) continue;
        const cell = logSheet.getRange(row, col);
        if (!cell.getValue()) {
          cell.setValue(e.infraction);
          added++;
          movedCalloffs.push(e.name + ': 2nd ' + e.infraction + ' on ' + e.date + ' went to ' + shiftDay(e.date, offset));
          return;
        }
      }
    }
    errors.push('No blank cell near ' + e.date + ' for extra call-off: ' + e.name);
  });

  // Build a set of calloff name+date combos to skip WO writes for same-batch conflicts
  const calloffKeys = new Set();
  entries.forEach(e => {
    if (calloffTypes.includes(e.infraction)) calloffKeys.add(e.name + '|' + e.date);
  });

  if (woSheet) {
    let fullRow = 3; while (woSheet.getRange(fullRow, 1).getValue()) fullRow++;
    let partialRow = 3; while (woSheet.getRange(partialRow, 7).getValue()) partialRow++;

    woExpiration.fullShifts.forEach(wo => {
      if (calloffKeys.has(wo.name + '|' + wo.woDate)) return;
      const parts = wo.woDate.split('-');
      const dateStr = parseInt(parts[1]) + '/' + parseInt(parts[2]) + '/' + parts[0];
      woSheet.getRange(fullRow, 1).setValue(wo.name);
      woSheet.getRange(fullRow, 2).setValue(dateStr);
      fullRow++;
    });

    woExpiration.partialDoorShifts.forEach(wo => {
      if (calloffKeys.has(wo.name + '|' + wo.woDate)) return;
      const parts = wo.woDate.split('-');
      const dateStr = parseInt(parts[1]) + '/' + parseInt(parts[2]) + '/' + parts[0];
      woSheet.getRange(partialRow, 7).setValue(wo.name);
      woSheet.getRange(partialRow, 8).setValue(dateStr);
      partialRow++;
    });

    // Remove WO Expiration entries for WOs that were replaced by calloffs, then shift up
    if (replacedWOs.length > 0) {
      let removed = 0;

      function normalizeDate(d) {
        if (!d) return '';
        if (d instanceof Date) {
          return (d.getMonth()+1) + '/' + d.getDate() + '/' + d.getFullYear();
        }
        var parts = d.toString().split('-');
        if (parts.length === 3 && parts[0].length === 4) {
          return parseInt(parts[1]) + '/' + parseInt(parts[2]) + '/' + parts[0];
        }
        return d.toString();
      }

      function isMatch(name, date) {
        var nd = normalizeDate(date);
        for (var w = 0; w < replacedWOs.length; w++) {
          if (name === replacedWOs[w].name && nd === normalizeDate(replacedWOs[w].date)) return true;
        }
        return false;
      }

      // Collect, filter, and rewrite full shifts (columns 1-2)
      var fullEntries = [];
      for (var r = 3; woSheet.getRange(r, 1).getValue(); r++) {
        var name = woSheet.getRange(r, 1).getValue().toString().trim();
        var date = woSheet.getRange(r, 2).getValue();
        if (isMatch(name, date)) { removed++; } else { fullEntries.push([name, date]); }
      }
      var fullEndRow = r - 1;
      if (fullEndRow >= 3) woSheet.getRange(3, 1, fullEndRow - 2, 2).clearContent();
      fullEntries.forEach(function(entry, i) {
        woSheet.getRange(3 + i, 1).setValue(entry[0]);
        woSheet.getRange(3 + i, 2).setValue(entry[1]);
      });

      // Collect, filter, and rewrite partial/door shifts (columns 7-8)
      var partialEntries = [];
      for (var r = 3; woSheet.getRange(r, 7).getValue(); r++) {
        var name = woSheet.getRange(r, 7).getValue().toString().trim();
        var date = woSheet.getRange(r, 8).getValue();
        if (isMatch(name, date)) { removed++; } else { partialEntries.push([name, date]); }
      }
      var partialEndRow = r - 1;
      if (partialEndRow >= 3) woSheet.getRange(3, 7, partialEndRow - 2, 2).clearContent();
      partialEntries.forEach(function(entry, i) {
        woSheet.getRange(3 + i, 7).setValue(entry[0]);
        woSheet.getRange(3 + i, 8).setValue(entry[1]);
      });
    }
  }

  SpreadsheetApp.getUi().alert('Added ' + added + ' infractions.' +
    (updated ? '\\nUpdated ' + updated + ' (replaced WO with calloff).' : '') +
    (typeof removed !== 'undefined' && removed ? '\\nRemoved ' + removed + ' from WO Expiration.' : '') + '\\n' +
    (movedCalloffs.length ? 'Same-day call-offs moved to a nearby blank cell:\\n' + movedCalloffs.join('\\n') + '\\n' : '') +
    (errors.length ? 'Errors: ' + errors.join(', ') : 'No errors.'));
}`;
}
