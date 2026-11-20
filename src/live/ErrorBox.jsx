import React from 'react';
import { AlertTriangle } from 'lucide-react';

export default function ErrorBox({ message }) {
  return (
    <div role="alert" className="mt-4 mb-6 p-4 bg-red-50 border border-red-200 rounded-lg text-sm text-red-800 flex gap-2">
      <AlertTriangle size={18} className="shrink-0 mt-0.5"/>
      <div><p className="font-semibold">Couldn't load data</p><p>{message}</p></div>
    </div>
  );
}
