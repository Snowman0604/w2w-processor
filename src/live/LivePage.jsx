import React, { useState, useCallback } from 'react';
import { Lock, LogOut } from 'lucide-react';
import { fetchW2W, passcodeStore } from './w2wClient.js';
import DailyProcessor from './DailyProcessor.jsx';
import RawData from './RawData.jsx';
import ErrorBox from './ErrorBox.jsx';

// Sections of the live page. Add future features (emails, sick leave...) as new entries here.
const SECTIONS = [
  { id: 'daily', label: 'Daily processing', Component: DailyProcessor },
  { id: 'raw', label: 'Connection test', Component: RawData }
];

export default function LivePage() {
  const [passcode, setPasscode] = useState(passcodeStore.get());
  const [passcodeInput, setPasscodeInput] = useState('');
  const [checking, setChecking] = useState(false);
  const [gateError, setGateError] = useState('');
  const [sectionId, setSectionId] = useState(SECTIONS[0].id);

  const lock = useCallback((message = '') => {
    passcodeStore.clear();
    setPasscode('');
    setGateError(message);
  }, []);

  // What every section uses to fetch; a rejected passcode sends the user back to the unlock form
  const request = useCallback(async (resource, params) => {
    try {
      return await fetchW2W(resource, params, passcode);
    } catch (e) {
      if (e.status === 401) lock(e.message);
      throw e;
    }
  }, [passcode, lock]);

  // The passcode is checked against the server before anything is shown
  const unlock = async (e) => {
    e.preventDefault();
    const code = passcodeInput.trim();
    if (!code) return;
    setChecking(true);
    setGateError('');
    try {
      await fetchW2W('positions', {}, code);
      passcodeStore.set(code);
      setPasscode(code);
      setPasscodeInput('');
    } catch (err) {
      setGateError(err.message);
    } finally {
      setChecking(false);
    }
  };

  const Section = SECTIONS.find(s => s.id === sectionId).Component;

  return (
    <div className="min-h-screen bg-gradient-to-br from-slate-50 to-slate-100 p-4">
      <div className="max-w-6xl mx-auto">
        <div className="bg-white rounded-xl shadow-lg p-6 mb-6">
          <div className="flex items-center justify-between flex-wrap gap-4">
            <div>
              <h1 className="text-2xl font-bold text-slate-800">W2W Live Data <span className="align-middle text-xs font-semibold text-amber-800 bg-amber-100 px-2 py-0.5 rounded-full">BETA</span></h1>
              <p className="text-slate-500 mt-1">Attendance processing straight from the WhenToWork API (read-only)</p>
            </div>
            <div className="flex items-center gap-2">
              <a href="/" className="px-4 py-2 bg-slate-100 hover:bg-slate-200 rounded-lg text-sm">Attendance Helper</a>
              {passcode && (
                <button onClick={() => lock()} className="flex items-center gap-2 px-4 py-2 bg-slate-100 hover:bg-slate-200 rounded-lg text-sm">
                  <LogOut size={16}/> Lock
                </button>
              )}
            </div>
          </div>
        </div>

        {!passcode ? (
          <form onSubmit={unlock} className="bg-white rounded-xl shadow-lg p-6 max-w-md mx-auto">
            <h2 className="font-semibold text-slate-800 mb-1 flex items-center gap-2"><Lock size={18} className="text-blue-600"/> Enter page passcode</h2>
            <p className="text-sm text-slate-500 mb-4">Staff schedules are private, so this page needs the passcode your manager set up. It is not your W2W password.</p>
            <input type="password" value={passcodeInput} onChange={e => setPasscodeInput(e.target.value)} autoFocus autoComplete="off" maxLength={200}
              aria-label="Page passcode" className="w-full px-3 py-2 border rounded-lg mb-3"/>
            <button type="submit" disabled={!passcodeInput.trim() || checking} className="w-full px-4 py-2 bg-blue-600 hover:bg-blue-700 disabled:bg-slate-300 text-white font-semibold rounded-lg">
              {checking ? 'Checking…' : 'Unlock'}
            </button>
            {gateError && <ErrorBox message={gateError}/>}
          </form>
        ) : (
          <>
            <div className="flex gap-2 mb-4 flex-wrap">
              {SECTIONS.map(s => (
                <button key={s.id} onClick={() => setSectionId(s.id)}
                  className={`px-4 py-2 rounded-lg font-medium ${sectionId === s.id ? 'bg-blue-600 text-white' : 'bg-white text-slate-600 hover:bg-slate-50'}`}>
                  {s.label}
                </button>
              ))}
            </div>
            <Section request={request}/>
          </>
        )}
      </div>
    </div>
  );
}
