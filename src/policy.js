// Attendance policy rules shared by the W2W processor and the email generator

export const NEW_RULES_START = new Date(2026, 10, 30);

export function parseDate(dateStr) {
  if (!dateStr) return null;
  // Strip day-of-week suffix "12/09/2025 Tue" -> "12/09/2025"
  const cleaned = dateStr.toString().replace(/\s+(Sun|Mon|Tue|Wed|Thu|Fri|Sat).*$/i, '').trim();
  const d = new Date(cleaned);
  return isNaN(d) ? null : d;
}

// Decided by the shift date; undated (historical) items always use the original rules
export function usesNewRules(shiftDate) {
  const d = shiftDate instanceof Date ? shiftDate : parseDate(shiftDate);
  return !!d && !isNaN(d) && d >= NEW_RULES_START;
}

// The Morrison toggle only affects pre-cutoff call-offs, so hide it once none can be affected
export function shouldShowMorrisonToggle(calloffEntries, today = new Date()) {
  return !usesNewRules(today) || calloffEntries.some(e => !usesNewRules(e.shiftDate));
}

export function isWithinDays(date1, date2, days) {
  const d1 = parseDate(date1);
  const d2 = parseDate(date2);
  if (!d1 || !d2) return false;
  d1.setHours(0,0,0,0);
  d2.setHours(0,0,0,0);
  // WO can be within 14 days before or after the infraction
  const diffTime = Math.abs(d1.getTime() - d2.getTime());
  const diffDays = diffTime / (1000 * 60 * 60 * 24);
  return diffDays <= days;
}

export function getInfractionPoints(type) {
  return { 'NS/C': 1, 'NS/LC': 2, 'NS/NC': 3, 'NS/S': 0, 'NS/LS': 1 }[type] || 0;
}

// Attendance Policy Rules Engine
export const AttendancePolicyEngine = {
  sickKeywords: [
    'sick', 'ill', 'fever', 'cough', 'cold', 'flu', 'nausea', 'vomit',
    'headache', 'migraine', 'stomach', 'broken', 'injury', 'injured',
    'doctor', 'hospital', 'clinic', 'health', 'medical', 'unwell',
    'not feeling well', "don't feel well", 'feeling unwell', 'throat',
    'sore', 'ache', 'pain', 'dizzy', 'diarrhea', 'covid', 'virus'
  ],

  academicKeywords: ['prelim', 'exam', 'final', 'finals', 'midterm', 'test'],

  isWeekendMorningShift(date, shiftTime) {
    const dayOfWeek = date.getDay();
    const isWeekend = dayOfWeek === 0 || dayOfWeek === 6;
    if (!isWeekend) return false;
    const timeMatch = shiftTime.match(/(\d{1,2}):?(\d{2})?\s*(am|pm)?/i);
    if (!timeMatch) return false;
    let hour = parseInt(timeMatch[1]);
    const ampm = timeMatch[3]?.toLowerCase();
    if (ampm === 'pm' && hour !== 12) hour += 12;
    if (ampm === 'am' && hour === 12) hour = 0;
    return hour < 14;
  },

  isTuesdayOrThursday(date) {
    const day = date.getDay();
    return day === 2 || day === 4;
  },

  isEveningShift(shiftTime) {
    const timeMatch = shiftTime.match(/(\d{1,2}):?(\d{2})?\s*(am|pm)?/i);
    if (!timeMatch) return false;
    let hour = parseInt(timeMatch[1]);
    const ampm = timeMatch[3]?.toLowerCase();
    if (ampm === 'pm' && hour !== 12) hour += 12;
    if (ampm === 'am' && hour === 12) hour = 0;
    return hour >= 16;
  },

  calculateHoursNotice(requestedDate, shiftDate, shiftTime) {
    const timeMatch = shiftTime.match(/(\d{1,2}):?(\d{2})?\s*(am|pm)?/i);
    if (!timeMatch) return 999;
    let hour = parseInt(timeMatch[1]);
    const minutes = parseInt(timeMatch[2] || '0');
    const ampm = timeMatch[3]?.toLowerCase();
    if (ampm === 'pm' && hour !== 12) hour += 12;
    if (ampm === 'am' && hour === 12) hour = 0;
    const shiftDateTime = new Date(shiftDate);
    shiftDateTime.setHours(hour, minutes, 0, 0);
    const diffMs = shiftDateTime - requestedDate;
    return diffMs / (1000 * 60 * 60);
  },

  determineInfractionType(entry, options = {}) {
    const { shiftDate, shiftTime, requestedDate, comment, isPickup, isHostShift } = entry;
    const nsCWindow = typeof options.nsCWindow === 'number' ? options.nsCWindow : 48;
    const allowAnyDay2Days = !!options.allowAnyDay2Days;
    // Under the new rules prelims always count, as if the Morrison toggle were on
    const morrisonMode = !!options.morrisonMode || usesNewRules(shiftDate);

    if (isPickup) {
      return {
        type: isHostShift ? 'WO Host' : 'WO',
        reason: isHostShift ? 'Door shift covered (half of a host WO)' : 'Shift covered by another employee',
        points: isHostShift ? -1 / WOPolicy.HALVES_PER_HOST_WO : -1
      };
    }

    const commentLower = (comment || '').toLowerCase();
    const hoursNotice = this.calculateHoursNotice(requestedDate, shiftDate, shiftTime);

    const hasPrelim = this.academicKeywords.some(kw => new RegExp(`\\b${kw}\\b`).test(commentLower));
    const hasFinal = /\bfinals?\b/.test(commentLower);

    // Morrison Toggle: no exam excusal - exam call-offs fall through to the sick and notice rules
    if ((hasPrelim || hasFinal) && !morrisonMode) {
      const reason = hasFinal ? 'Final exam - excused absence' : 'Prelim exam - excused absence';
      return { type: 'Prelim', reason, points: 0 };
    }

    const isSick = this.sickKeywords.some(kw =>
      kw.includes(' ') ? commentLower.includes(kw) : new RegExp(`\\b${kw}\\b`).test(commentLower)
    );

    if (isSick) {
      const isWeekendMorning = this.isWeekendMorningShift(shiftDate, shiftTime);
      if (hoursNotice >= 2 || isWeekendMorning) {
        return { type: 'NS/S', reason: `Sick callout with ${hoursNotice.toFixed(1)} hours notice`, points: 0 };
      } else {
        return { type: 'NS/LS', reason: `Late sick callout - only ${hoursNotice.toFixed(1)} hours notice`, points: 1 };
      }
    }

    if (!requestedDate || hoursNotice < 0) {
      return { type: 'NS/NC', reason: 'No show / No call - no prior notice given', points: 3 };
    }

    if (allowAnyDay2Days) {
      const reqDay = new Date(requestedDate.getFullYear(), requestedDate.getMonth(), requestedDate.getDate());
      const shiftDay = new Date(shiftDate.getFullYear(), shiftDate.getMonth(), shiftDate.getDate());
      const diffDays = (shiftDay - reqDay) / (1000 * 60 * 60 * 24);
      if (diffDays >= 2) {
        return { type: 'NS/C', reason: `Called out ${diffDays.toFixed(0)} days before shift (2-day rule)`, points: 1 };
      }
    }

    if (hoursNotice >= nsCWindow) {
      return { type: 'NS/C', reason: `Called out with ${hoursNotice.toFixed(1)} hours notice (>${nsCWindow}h)`, points: 1 };
    } else {
      return { type: 'NS/LC', reason: `Late callout - only ${hoursNotice.toFixed(1)} hours notice (<${nsCWindow}h)`, points: 2 };
    }
  }
};

// Make-up (WO) rules shared by the W2W processor and the email generator
export const WOPolicy = {
  HOST_CAP: 3,           // At most 3 host WOs count toward infraction points; regular WOs are uncapped
  HALVES_PER_HOST_WO: 2, // A door pickup is half a host shift; any two halves make one host WO
  WINDOW_DAYS: 14,

  // How many WOs can make up one infraction; the original rules allow one for every type
  maxMakeups(type, date) {
    if (!usesNewRules(date)) return 1;
    return { 'NS/LC': 2, 'NS/NC': 0 }[type] ?? 1;
  },

  // Same-day door pickups for one person are a full host shift; a lone pickup is a half
  splitHostPickups(pickups, keyOf) {
    const byKey = {};
    pickups.forEach(p => {
      const key = keyOf(p);
      if (!byKey[key]) byKey[key] = [];
      byKey[key].push(p);
    });
    const full = [], halves = [];
    Object.values(byKey).forEach(group => {
      if (group.length >= this.HALVES_PER_HOST_WO) full.push(group[0]);
      else halves.push(...group);
    });
    return { full, halves };
  },

  // Pairs halves oldest-first (any days); each pair is a host WO dated by the half that completes it.
  // Two halves on the same day therefore make one WO, never two.
  pairHalves(halfDates) {
    const sorted = halfDates.filter(d => parseDate(d)).sort((a, b) => parseDate(a) - parseDate(b));
    const paired = [];
    for (let i = this.HALVES_PER_HOST_WO - 1; i < sorted.length; i += this.HALVES_PER_HOST_WO) paired.push(sorted[i]);
    return paired;
  },

  // Removes and returns the first WO in pool that fits; host WOs stop counting once HOST_CAP are used
  take(pool, state, fits = () => true) {
    const i = pool.findIndex(wo => fits(wo) && (!wo.isHost || state.hostUsed < this.HOST_CAP));
    if (i === -1) return null;
    const [wo] = pool.splice(i, 1);
    if (wo.isHost) state.hostUsed++;
    return wo;
  }
};

// Applies one employee's WOs (oldest first; consumed from availableWos) to their infractions.
// infractions are the dated NS-C Log entries; missingCounts are Infraction List counts with no log date.
export function scoreInfractions(infractions, missingCounts, availableWos, today = new Date()) {
  const woState = { hostUsed: 0 };
  const allInfractions = [];

  // First, add infractions from NS-C Log (these have dates)
  infractions.forEach(inf => {
    const infDate = parseDate(inf.date);
    const twoWeeksAfter = infDate ? new Date(infDate) : null;
    if (twoWeeksAfter) twoWeeksAfter.setDate(twoWeeksAfter.getDate() + 14);
    const windowClosed = twoWeeksAfter && today > twoWeeksAfter;

    let pts = getInfractionPoints(inf.type);
    let status = '';

    if (pts > 0) {
      const maxMakeups = WOPolicy.maxMakeups(inf.type, inf.date);
      let madeUp = 0;
      while (madeUp < maxMakeups && WOPolicy.take(availableWos, woState,
        wo => isWithinDays(wo.woDate, inf.date, WOPolicy.WINDOW_DAYS))) {
        madeUp++;
      }
      pts = Math.max(0, pts - madeUp);

      if (maxMakeups === 0) {
        status = ' (cannot be made up)';
      } else if (madeUp === maxMakeups) {
        status = ' (already made up)';
      } else if (madeUp > 0) {
        status = windowClosed
          ? ` (${madeUp} of ${maxMakeups} made up - can no longer make up the rest)`
          : ` (${madeUp} of ${maxMakeups} made up)`;
      } else if (windowClosed) {
        status = ' (can no longer make up at this time)';
      }
    }

    allInfractions.push({ ...inf, points: pts, status, hasDate: true });
  });

  // Then add missing infractions from Infraction List counts (no dates, but match with remaining WOs)
  const addMissingInfractions = (count, type, basePts) => {
    for (let i = 0; i < count; i++) {
      let pts = basePts;
      let status = '';

      if (basePts > 0) {
        // Try to match with remaining WOs (these would be older, already expired make-up windows)
        if (WOPolicy.take(availableWos, woState)) {
          status = ' (already made up)';
          pts = Math.max(0, pts - 1);
        } else {
          // No WO and no date means it's historical and can no longer be made up
          status = ' (can no longer make up at this time)';
        }
      }

      allInfractions.push({ type, points: pts, status, hasDate: false, date: null });
    }
  };

  addMissingInfractions(missingCounts.nsc, 'NS/C', 1);
  addMissingInfractions(missingCounts.nslc, 'NS/LC', 2);
  addMissingInfractions(missingCounts.nsnc, 'NS/NC', 3);
  addMissingInfractions(missingCounts.nss, 'NS/S', 0);
  addMissingInfractions(missingCounts.nsls, 'NS/LS', 1);

  // Sort: dated infractions first (by date), then undated ones
  allInfractions.sort((a, b) => {
    if (a.hasDate && b.hasDate) return new Date(a.date) - new Date(b.date);
    if (a.hasDate) return -1;
    if (b.hasDate) return 1;
    return 0;
  });

  return allInfractions;
}
