/**
 * @license
 * SPDX-License-Identifier: Apache-2.0
 */

import React, { useState } from 'react';
import { Table, FileText, Download } from 'lucide-react';
import { FileData, Category, DEPOT_CODES } from '../types';

interface ConsolidationPreviewProps {
  files: FileData[];
}

export default function ConsolidationPreview({ files }: ConsolidationPreviewProps) {
  const [selectedCategory, setSelectedCategory] = useState<Category>('KSRTC');

  // Filter files by category
  const categoryFiles = files.filter(f => f.category === selectedCategory);

  const formatCurrency = (val: number | null) => {
    if (val === null || val === undefined) return '—';
    return new Intl.NumberFormat('en-IN', {
      style: 'currency',
      currency: 'INR',
      maximumFractionDigits: 2
    }).format(val);
  };

  // Prepare consolidation rows
  const consolidationData = DEPOT_CODES.map((code, idx) => {
    const match = categoryFiles.find(f => f.depotName.toUpperCase() === code.toUpperCase());
    return {
      sl: idx + 1,
      depotCode: code,
      employeeCount: match ? match.employeeCount : null,
      auditedAmount: match ? match.auditedAmount : null,
      fileName: match ? match.fileName : null,
      hasMismatch: match ? match.hasMismatch : false
    };
  });

  // Calculate totals for active consolidation
  const totalMappedDepots = consolidationData.filter(d => d.auditedAmount !== null).length;
  const totalEmployeesConsolidated = consolidationData.reduce((sum, d) => sum + (d.employeeCount || 0), 0);
  const totalAmountConsolidated = consolidationData.reduce((sum, d) => sum + (d.auditedAmount || 0), 0);

  return (
    <div className="w-full max-w-7xl mx-auto bg-slate-900 border border-slate-800 rounded-xl overflow-hidden shadow-lg mb-8">
      {/* Header & Category Selection */}
      <div className="p-6 border-b border-slate-800 bg-slate-900/50">
        <div className="flex flex-col md:flex-row md:items-center md:justify-between gap-4 mb-4">
          <div>
            <h3 className="text-lg font-bold text-white flex items-center gap-2">
              <Table className="w-5 h-5 text-indigo-400" />
              Consolidation Live Preview
            </h3>
            <p className="text-slate-700 text-xs mt-1">
              Preview the compiled depot ledger for all 95 standardized transit depot codes before exporting.
            </p>
          </div>
          
          {/* Active Summary pill */}
          <div className="flex gap-4 text-xs bg-slate-950 px-4 py-2 rounded-lg border border-slate-850">
            <div>
              <span className="text-slate-700">Mapped Depots: </span>
              <span className="text-slate-500 font-bold">{totalMappedDepots} / 95</span>
            </div>
            <div className="border-l border-slate-800 pl-4">
              <span className="text-slate-700">Employees: </span>
              <span className="text-indigo-400 font-bold">{totalEmployeesConsolidated}</span>
            </div>
            <div className="border-l border-slate-800 pl-4">
              <span className="text-slate-700">Audited Sum: </span>
              <span className="text-emerald-400 font-bold">{formatCurrency(totalAmountConsolidated)}</span>
            </div>
          </div>
        </div>

        {/* Category Toggles */}
        <div className="flex flex-wrap gap-2">
          {(['KSRTC', 'Chalo', 'Chalo Swift', 'KURTC'] as const).map((category) => (
            <button
              key={category}
              id={`cons-tab-${category.toLowerCase().replace(' ', '-')}`}
              onClick={() => setSelectedCategory(category)}
              className={`px-4 py-2 rounded-lg text-xs font-semibold border transition ${
                selectedCategory === category
                  ? 'bg-indigo-600 border-indigo-500 text-white shadow-md'
                  : 'bg-slate-950 border-slate-800 text-slate-600 hover:text-slate-200'
              }`}
            >
              {category} Consolidation
            </button>
          ))}
        </div>
      </div>

      {/* Grid Layout of the 95 Depot Codes */}
      <div className="p-6">
        <div className="grid grid-cols-1 sm:grid-cols-2 md:grid-cols-3 lg:grid-cols-4 gap-4 max-h-[500px] overflow-y-auto pr-2">
          {consolidationData.map((row) => {
            const hasData = row.auditedAmount !== null;
            return (
              <div
                key={row.depotCode}
                className={`p-4 rounded-xl border flex flex-col justify-between transition ${
                  hasData
                    ? row.hasMismatch
                      ? 'bg-amber-950/10 border-amber-800/60 shadow-amber-950/5'
                      : 'bg-slate-950 border-slate-800/80 hover:border-slate-700'
                    : 'bg-slate-950/40 border-slate-900 opacity-60'
                }`}
              >
                <div className="flex items-center justify-between mb-3">
                  <span className="text-[10px] text-slate-800 font-mono font-bold">#{row.sl}</span>
                  <span className="text-sm font-bold text-white tracking-wide bg-slate-900 border border-slate-850 px-2 py-0.5 rounded">
                    {row.depotCode}
                  </span>
                </div>
                
                {hasData ? (
                  <div className="space-y-1.5">
                    <div className="flex items-center justify-between text-xs">
                      <span className="text-slate-700">Employees</span>
                      <span className="text-slate-500 font-semibold">{row.employeeCount}</span>
                    </div>
                    <div className="flex items-center justify-between text-xs">
                      <span className="text-slate-700">Audited Amount</span>
                      <span className={`font-mono font-bold ${row.hasMismatch ? 'text-amber-400' : 'text-emerald-400'}`}>
                        {formatCurrency(row.auditedAmount)}
                      </span>
                    </div>
                    {row.fileName && (
                      <div className="text-[10px] text-slate-700 truncate mt-2 pt-1.5 border-t border-slate-900 flex items-center gap-1">
                        <FileText className="w-3 h-3 text-slate-800 shrink-0" />
                        <span className="truncate" title={row.fileName}>{row.fileName}</span>
                      </div>
                    )}
                  </div>
                ) : (
                  <div className="flex flex-col items-center justify-center py-4 text-center">
                    <span className="text-[11px] text-slate-800 italic">No report uploaded</span>
                  </div>
                )}
              </div>
            );
          })}
        </div>
      </div>
    </div>
  );
}
