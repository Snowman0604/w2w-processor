// Parser for W2W pages
export const W2WParser = {
  // Page chrome W2W renders around each request row - never part of a name
  boilerplateLine: /^(?:home|schedules|employees|trades|time off|messaging|reports|on now|settings|help|signout|approve(?:\s+all)?|reject(?:\s+all)?|deny|clear all|check conflicts|comment to include.*|unassigned pickup requests|trades awaiting approval|recent posts|weekly tradeboard|monthly tradeboard|information|help on this topic|north star dining|shift in past)$/i,

  // Chrome words and position codes that can end up glued in front of a name when the paste wraps
  stopWords: ['check', 'conflicts', 'approve', 'approval', 'reject', 'deny', 'comment',
              'unassigned', 'pickup', 'pickups', 'request', 'requests', 'shift', 'past',
              'trades', 'awaiting', 'clear', 'information', 'recent', 'posts', 'tradeboard',
              'fsw', 'din', 'host', 'br', 'stu', 'student', 'supe', 'actual'],

  // Name tokens must start with a capital, so lowercase chrome ("conflicts") can't be read as a name
  namePattern: /[A-Z][A-Za-z'\u2019.-]*(?:\s+[A-Z][A-Za-z'\u2019.-]*){1,3}/,
  datePattern: /(?:Mon|Tue|Wed|Thu|Fri|Sat|Sun)[a-z]*,?\s+(?:Jan|Feb|Mar|Apr|May|Jun|Jul|Aug|Sep|Oct|Nov|Dec)[a-z]*\.?\s+\d{1,2},?\s+\d{4}/,
  timePattern: /\d{1,2}(?::\d{2})?\s*[ap]\.?m?\.?\s*-\s*\d{1,2}(?::\d{2})?\s*[ap]\.?m?\.?/,
  separator: /\s+/,

  cleanLines(text) {
    return text
      .replace(/\r/g, '')
      .split('\n')
      .map(line => line.replace(/\t/g, ' ').replace(/\s+/g, ' ').trim())
      .filter(line => line && !this.boilerplateLine.test(line));
  },

  // Everything after the shift time is the position, up to the row's buttons/notes
  cleanPosition(rest) {
    return (rest || '')
      .replace(/\b(?:Approve|Reject|Deny|Comment to include|Check conflicts|Shift in past)\b.*$/i, '')
      .replace(/\s+/g, ' ')
      .trim();
  },

  startsWithStopWord(name) {
    const first = name.trim().split(/\s+/)[0].toLowerCase();
    return this.stopWords.includes(first);
  },

  buildPickupEntry(name, dateStr, timeStr, rest, rawText) {
    const shiftDate = new Date(dateStr.trim());
    if (isNaN(shiftDate)) return null;
    const position = this.cleanPosition(rest);

    return {
      name: this.formatName(name.trim()),
      shiftDate,
      shiftTime: timeStr.replace(/\s+/g, ' ').trim(),
      requestedDate: new Date(),
      comment: 'Shift pickup',
      isPickup: true,
      isHostShift: /\b(?:host|door)\b/i.test(position),
      rawText
    };
  },

  // Name | Date | Time | Position, composed from the pieces above
  buildRowPattern(prefix, tail, flags) {
    const sep = this.separator.source;
    return new RegExp(
      `${prefix}(${this.namePattern.source})${sep}(${this.datePattern.source})${sep}` +
      `(${this.timePattern.source})${tail.source}`,
      flags
    );
  },

  parsePickupPage(text) {
    const lines = this.cleanLines(text);
    const rowPattern = this.buildRowPattern('^', /\s*(.*)$/, '');

    const entries = [];
    for (const line of lines) {
      // Each request is one table row: Name | Date | Time | Position
      let candidate = line;
      for (let attempt = 0; attempt < 5 && candidate; attempt++) {
        const match = candidate.match(rowPattern);
        if (!match) break;
        if (this.startsWithStopWord(match[1])) {
          candidate = candidate.replace(/^\S+\s+/, '');
          continue;
        }
        const entry = this.buildPickupEntry(match[1], match[2], match[3], match[4], line);
        if (entry) entries.push(entry);
        break;
      }
    }

    if (entries.length > 0) return entries;
    // Fall back to a flat scan for pastes where a row wraps across several lines
    return this.parsePickupBlob(lines);
  },

  parsePickupBlob(lines) {
    const fullText = lines.join(' ');
    const pickupPattern = this.buildRowPattern('', /(?:)/, 'g');

    const rows = [];
    let match;
    while ((match = pickupPattern.exec(fullText)) !== null) {
      if (this.startsWithStopWord(match[1])) {
        // Retry from just after the offending word so the real name can match
        pickupPattern.lastIndex = match.index + match[1].split(/\s+/)[0].length + 1;
        continue;
      }
      rows.push({ match, start: match.index, end: match.index + match[0].length });
    }

    // The position sits between the end of a row and the start of the next one
    const entries = [];
    rows.forEach((row, i) => {
      const stop = Math.min(rows[i + 1] ? rows[i + 1].start : fullText.length, row.end + 60);
      const rest = fullText.substring(row.end, stop);
      const entry = this.buildPickupEntry(row.match[1], row.match[2], row.match[3], rest, row.match[0] + rest);
      if (entry) entries.push(entry);
    });

    return entries;
  },
  
  parseCalloffPage(text) {
    const entries = [];
    const fullText = text.replace(/\n/g, ' ').replace(/\s+/g, ' ');
    const calloffPattern = /(?:Approve\s+Deny\s+|Deny\s+)?([A-Z][a-z]+\s+[A-Z][a-z'-]+(?:\s+[A-Z][a-z'-]+)?)\s+((?:Mon|Tue|Wed|Thu|Fri|Sat|Sun)[a-z]*,?\s+(?:Jan|Feb|Mar|Apr|May|Jun|Jul|Aug|Sep|Oct|Nov|Dec)[a-z]*\s+\d{1,2},?\s+\d{4})/gi;
    
    const matches = [];
    let match;
    while ((match = calloffPattern.exec(fullText)) !== null) {
      matches.push({
        name: match[1].trim(),
        dateStr: match[2].trim(),
        index: match.index,
        endIndex: match.index + match[0].length
      });
    }
    
    const skipWords = ['from', 'through', 'comment', 'requested', 'approve', 'deny', 
                       'days', 'choose', 'want', 'published', 'unassigned', 'date', 'time',
                       'student', 'supe', 'fsw', 'din', 'host', 'br'];
    const processed = new Set();
    
    for (let i = 0; i < matches.length; i++) {
      const m = matches[i];
      if (skipWords.some(w => m.name.toLowerCase().split(/\s+/).some(part => part === w))) continue;
      
      const parsedDate = new Date(m.dateStr);
      if (isNaN(parsedDate)) continue;
      
      const key = `${m.name}|${parsedDate.toISOString().split('T')[0]}`;
      if (processed.has(key)) continue;
      processed.add(key);
      
      const endIdx = matches[i + 1] ? matches[i + 1].index : fullText.length;
      const entryText = fullText.substring(m.endIndex, endIdx);
      
      const timeMatch = entryText.match(/(\d{1,2}:?\d{0,2}\s*[ap]m?\s*-\s*\d{1,2}:?\d{0,2}\s*[ap]m?)/i);
      const shiftTime = timeMatch ? timeMatch[1] : '5:15pm - 9:05pm';
      
      let comment = '';
      const commentMatch = entryText.match(/(?:Published\s+)?(?:\d+\s+)?([A-Za-z][\w\s,'():/-]+?)(?:Jan|Feb|Mar|Apr|May|Jun|Jul|Aug|Sep|Oct|Nov|Dec)-\d/i);
      if (commentMatch) {
        comment = commentMatch[1].trim()
          .replace(/Comment to include.*/i, '')
          .replace(/Choose if want.*/i, '')
          .trim();
      }
      
      let requestedDate = new Date();
      const reqMatch = entryText.match(/(Jan|Feb|Mar|Apr|May|Jun|Jul|Aug|Sep|Oct|Nov|Dec)-(\d{1,2})\s*-\s*(\d{1,2}):(\d{2})([ap])/i);
      if (reqMatch) {
        const monthNames = ['Jan', 'Feb', 'Mar', 'Apr', 'May', 'Jun', 'Jul', 'Aug', 'Sep', 'Oct', 'Nov', 'Dec'];
        const monthIndex = monthNames.findIndex(mn => mn.toLowerCase() === reqMatch[1].toLowerCase());
        let hour = parseInt(reqMatch[3]);
        const minute = parseInt(reqMatch[4]);
        const ampm = reqMatch[5].toLowerCase();
        if (ampm === 'p' && hour !== 12) hour += 12;
        if (ampm === 'a' && hour === 12) hour = 0;
        // W2W omits the year - take the shift's year, rolling back one if that puts the request months after the shift
        const shiftYear = parsedDate.getFullYear();
        requestedDate = new Date(shiftYear, monthIndex, parseInt(reqMatch[2]), hour, minute);
        if (requestedDate - parsedDate > 180 * 24 * 60 * 60 * 1000) {
          requestedDate = new Date(shiftYear - 1, monthIndex, parseInt(reqMatch[2]), hour, minute);
        }
      }
      
      // Each conflicting shift ("Dec 12, 2026 10:20am - 2:50pm FSW LUN") is its own call-off,
      // so a two-shift day counts twice
      const shiftPattern = new RegExp(`((?:Jan|Feb|Mar|Apr|May|Jun|Jul|Aug|Sep|Oct|Nov|Dec)[a-z]*\\.?\\s+\\d{1,2},?\\s+\\d{4})\\s+(${this.timePattern.source})`, 'gi');
      const shifts = [...entryText.matchAll(shiftPattern)]
        .map(s => ({ date: new Date(s[1]), time: s[2].replace(/\s+/g, ' ').trim() }))
        .filter(s => !isNaN(s.date));
      if (shifts.length === 0) shifts.push({ date: parsedDate, time: shiftTime });

      shifts.forEach(s => entries.push({
        name: this.formatName(m.name),
        shiftDate: s.date,
        shiftTime: s.time,
        requestedDate: requestedDate,
        comment: comment,
        isPickup: false,
        isHostShift: false,
        rawText: entryText.substring(0, 200)
      }));
    }
    
    return entries;
  },
  
  formatName(name) {
    const parts = name.trim().split(/\s+/);
    if (parts.length >= 2) {
      const firstName = parts[0];
      const lastName = parts.slice(1).join(' ');
      return `${lastName}, ${firstName}`;
    }
    return name;
  }
};
