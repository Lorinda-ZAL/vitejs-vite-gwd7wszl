import React, { useState } from 'react';
import * as XLSX from 'xlsx';
import { Upload, AlertTriangle, Clock, Ship, Calendar } from 'lucide-react';

interface VesselSchedule {
  vesselName: string;
  voyage: string;
  stackOpen: string;
  stackClose: string;
  containerCount: number;
  statusType: 'FIRM' | 'PROV'; // Tracks provisional vs firm statuses 🏷️
}

export const VesselStackModule: React.FC = () => {
  const [schedules, setSchedules] = useState<VesselSchedule[]>([
    { vesselName: 'MSC ALICANTE', voyage: '614A', stackOpen: '2026-06-25', stackClose: '2026-07-01', containerCount: 42, statusType: 'FIRM' },
    { vesselName: 'MSC BRINDISI', voyage: '993B', stackOpen: '2026-06-28', stackClose: '2026-07-04', containerCount: 18, statusType: 'PROV' },
    { vesselName: 'MACS MERKUR',  voyage: '241A', stackOpen: '2026-06-20', stackClose: '2026-06-29', containerCount: 65, statusType: 'FIRM' },
  ]);

  const [currentDate] = useState<string>('2026-06-30');

  const getStackStatus = (openStr: string, closeStr: string) => {
    const today = new Date(currentDate);
    const openDate = new Date(openStr);
    const closeDate = new Date(closeStr);
    today.setHours(0,0,0,0); openDate.setHours(0,0,0,0); closeDate.setHours(0,0,0,0);

    if (today > closeDate) return 'CLOSED';
    if (today < openDate) return 'NOT_OPEN';

    const diffTime = closeDate.getTime() - today.getTime();
    const diffDays = Math.ceil(diffTime / (1000 * 60 * 60 * 24));

    if (diffDays <= 2) return 'CLOSING_SOON';
    return 'OPEN';
  };
  const handleScheduleUpload = (e: React.ChangeEvent<HTMLInputElement>) => {
    const file = e.target.files?.[0];
    if (!file) return;

    const reader = new FileReader();
    reader.onload = (evt) => {
      try {
        const bstr = evt.target?.result;
        const wb = XLSX.read(bstr, { type: 'binary' });
        const ws = wb.Sheets[wb.SheetNames[0]];
        const rawRows: any[] = XLSX.utils.sheet_to_json(ws);

        if (rawRows.length === 0) return alert('Spreadsheet contains no readable rows.');

        const parsedSchedules: VesselSchedule[] = rawRows.map(row => {
          // Parse status strings from spreadsheet column keys
          const rawStatus = String(row.Status_Type || row.Type || row.status || 'FIRM').toUpperCase().trim();
          const isProv = rawStatus.includes('PROV') || rawStatus.includes('TENTATIVE');
          
          return {
            vesselName: String(row.Vessel || row.Vessel_Name || 'UNKNOWN SHIP').toUpperCase().trim(),
            voyage: String(row.Voyage || 'N/A').toUpperCase().trim(),
            stackOpen: String(row.Stack_Open || '2026-06-01').trim(),
            stackClose: String(row.Stack_Close || '2026-06-05').trim(),
            containerCount: Number(row.Containers || row.count || 0),
            statusType: isProv ? 'PROV' : 'FIRM'
          };
        });

        setSchedules(parsedSchedules);
        alert(`Successfully imported ${parsedSchedules.length} vessel stack lines.`);
      } catch (err: any) {
        alert('Data extraction error: ' + err.message);
      }
    };
    reader.readAsBinaryString(file);
  };
  return (
    <div className="w-full bg-white p-5 rounded-lg shadow-md border-t-8 border-[#E31E24] space-y-5 text-xs font-semibold text-neutral-800">
      
      {/* Title Header Controls */}
      <div className="flex flex-col sm:flex-row items-center justify-between gap-3 border-b border-neutral-100 pb-3">
        <div>
          <h2 className="text-sm font-black text-neutral-900 uppercase tracking-wider flex items-center gap-1.5">
            <span>📅</span> Vessel Stack Timeline Monitor
          </h2>
          <p className="text-[11px] text-neutral-400 font-mono normal-case tracking-normal mt-0.5">
            Upload email pre-advice extracts to audit cutoff parameters.
          </p>
        </div>
        <label className="bg-neutral-900 hover:bg-neutral-800 text-white font-bold py-2 px-3 rounded uppercase tracking-wider text-[10px] flex items-center gap-1 cursor-pointer shadow-sm">
          <Upload className="w-3.5 h-3.5" /> Upload Stack Sheet
          <input type="file" accept=".xlsx, .xls, .csv" onChange={handleScheduleUpload} className="hidden" />
        </label>
      </div>

      {/* Proximity Threshold Alert Counters */}
      <div className="grid grid-cols-1 md:grid-cols-3 gap-3">
        <div className="flex items-center gap-3 bg-red-50/60 p-3 rounded border border-red-200 text-red-700">
          <AlertTriangle className="w-5 h-5 flex-shrink-0" />
          <div>
            <div className="text-[10px] text-neutral-400 uppercase tracking-wider font-bold">CLOSING NOW (&lt;48H)</div>
            <div className="text-base font-black font-mono">{schedules.filter(s => getStackStatus(s.stackOpen, s.stackClose) === 'CLOSING_SOON').length} Vessels Alerting</div>
          </div>
        </div>
        <div className="flex items-center gap-3 bg-emerald-50/60 p-3 rounded border border-emerald-200 text-emerald-700">
          <Clock className="w-5 h-5 flex-shrink-0" />
          <div>
            <div className="text-[10px] text-neutral-400 uppercase tracking-wider font-bold">ACTIVE OPEN STACKS</div>
            <div className="text-base font-black font-mono">{schedules.filter(s => getStackStatus(s.stackOpen, s.stackClose) === 'OPEN').length} Open Channels</div>
          </div>
        </div>
        <div className="flex items-center gap-3 bg-neutral-50 p-3 rounded border border-neutral-200 text-neutral-700">
          <Ship className="w-5 h-5 flex-shrink-0 text-neutral-400" />
          <div>
            <div className="text-[10px] text-neutral-400 uppercase tracking-wider font-bold">TOTAL REEFER VOLUME</div>
            <div className="text-base font-black font-mono">{schedules.reduce((acc, curr) => acc + curr.containerCount, 0)} Tracked Boxes</div>
          </div>
        </div>
      </div>
      return (
    <div className="w-full bg-white p-5 rounded-lg shadow-md border-t-8 border-[#E31E24] space-y-5 text-xs font-semibold text-neutral-800">
      
      {/* Title Header Controls */}
      <div className="flex flex-col sm:flex-row items-center justify-between gap-3 border-b border-neutral-100 pb-3">
        <div>
          <h2 className="text-sm font-black text-neutral-900 uppercase tracking-wider flex items-center gap-1.5">
            <span>📅</span> Vessel Stack Timeline Monitor
          </h2>
          <p className="text-[11px] text-neutral-400 font-mono normal-case tracking-normal mt-0.5">
            Upload email pre-advice extracts to audit cutoff parameters.
          </p>
        </div>
        <label className="bg-neutral-900 hover:bg-neutral-800 text-white font-bold py-2 px-3 rounded uppercase tracking-wider text-[10px] flex items-center gap-1 cursor-pointer shadow-sm">
          <Upload className="w-3.5 h-3.5" /> Upload Stack Sheet
          <input type="file" accept=".xlsx, .xls, .csv" onChange={handleScheduleUpload} className="hidden" />
        </label>
      </div>

      {/* Proximity Threshold Alert Counters */}
      <div className="grid grid-cols-1 md:grid-cols-3 gap-3">
        <div className="flex items-center gap-3 bg-red-50/60 p-3 rounded border border-red-200 text-red-700">
          <AlertTriangle className="w-5 h-5 flex-shrink-0" />
          <div>
            <div className="text-[10px] text-neutral-400 uppercase tracking-wider font-bold">CLOSING NOW (&lt;48H)</div>
            <div className="text-base font-black font-mono">{schedules.filter(s => getStackStatus(s.stackOpen, s.stackClose) === 'CLOSING_SOON').length} Vessels Alerting</div>
          </div>
        </div>
        <div className="flex items-center gap-3 bg-emerald-50/60 p-3 rounded border border-emerald-200 text-emerald-700">
          <Clock className="w-5 h-5 flex-shrink-0" />
          <div>
            <div className="text-[10px] text-neutral-400 uppercase tracking-wider font-bold">ACTIVE OPEN STACKS</div>
            <div className="text-base font-black font-mono">{schedules.filter(s => getStackStatus(s.stackOpen, s.stackClose) === 'OPEN').length} Open Channels</div>
          </div>
        </div>
        <div className="flex items-center gap-3 bg-neutral-50 p-3 rounded border border-neutral-200 text-neutral-700">
          <Ship className="w-5 h-5 flex-shrink-0 text-neutral-400" />
          <div>
            <div className="text-[10px] text-neutral-400 uppercase tracking-wider font-bold">TOTAL REEFER VOLUME</div>
            <div className="text-base font-black font-mono">{schedules.reduce((acc, curr) => acc + curr.containerCount, 0)} Tracked Boxes</div>
          </div>
        </div>
      </div>
