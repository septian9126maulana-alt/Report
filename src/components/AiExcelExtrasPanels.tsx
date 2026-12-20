import React from 'react';
import {
  AlertTriangle,
  BarChart3,
  CheckCircle2,
  FlaskConical,
  FunctionSquare,
  Wrench,
} from 'lucide-react';
import type {
  AiDataset,
  ExcelChartSpec,
  FormulaAuditReport,
  FormulaCompatibilityReport,
} from '../ai/types';

// ---------------------------------------------------------------------------
// 1. Crisp SVG Chart Renderer (Bar / Line / Pie)
// ---------------------------------------------------------------------------

const CHART_PALETTE = [
  '#4F46E5',
  '#2563EB',
  '#0D9488',
  '#059669',
  '#D97706',
  '#E11D48',
  '#7C3AED',
  '#0284C7',
  '#65A30D',
  '#EA580C',
  '#6366F1',
  '#64748B',
];

export const AiExcelChartPanel: React.FC<{ chart: ExcelChartSpec }> = ({ chart }) => {
  const data = chart.data;
  if (data.length === 0) {
    return (
      <div className="h-full flex items-center justify-center p-8 text-[13px] text-neutral-400">
        Tidak ada data numerik untuk divisualisasikan pada grafik.
      </div>
    );
  }

  const maxVal = Math.max(...data.map((d) => Math.abs(d.value)), 1);
  const totalVal = data.reduce((acc, d) => acc + Math.max(0, d.value), 0) || 1;

  // Pie chart geometry
  const pieSlices = React.useMemo(() => {
    let cumulative = 0;
    return data.map((d, idx) => {
      const share = Math.max(0, d.value) / totalVal;
      const startAngle = cumulative * 2 * Math.PI - Math.PI / 2;
      cumulative += share;
      const endAngle = cumulative * 2 * Math.PI - Math.PI / 2;
      const largeArc = share > 0.5 ? 1 : 0;
      const r = 82;
      const cx = 100;
      const cy = 100;
      const x1 = cx + r * Math.cos(startAngle);
      const y1 = cy + r * Math.sin(startAngle);
      const x2 = cx + r * Math.cos(endAngle);
      const y2 = cy + r * Math.sin(endAngle);
      const path =
        share >= 0.999
          ? `M ${cx} ${cy - r} A ${r} ${r} 0 1 1 ${cx - 0.01} ${cy - r} Z`
          : `M ${cx} ${cy} L ${x1} ${y1} A ${r} ${r} 0 ${largeArc} 1 ${x2} ${y2} Z`;
      return {
        ...d,
        share,
        path,
        color: CHART_PALETTE[idx % CHART_PALETTE.length],
      };
    });
  }, [data, totalVal]);

  return (
    <div
      data-testid="ai-chart-panel"
      className="flex-1 overflow-y-auto subtle-scroll p-4 sm:p-6 bg-white space-y-4"
    >
      <div className="flex items-start justify-between gap-2">
        <div>
          <div className="inline-flex items-center gap-1.5 text-[11px] font-medium text-indigo-600">
            <BarChart3 className="w-3.5 h-3.5" />
            <span>Grafik {chart.type.toUpperCase()}</span>
          </div>
          <h3 className="text-[14.5px] font-semibold text-neutral-950 mt-0.5">{chart.title}</h3>
          <p className="text-[11.5px] text-neutral-500">
            Sumbu Kategori: {chart.labelColumn} · Metrik: {chart.valueColumn} ({data.length} entri)
          </p>
        </div>
      </div>

      {chart.type === 'bar' && (
        <div className="p-4 rounded-lg border border-neutral-200/80 bg-[var(--surface-panel)] space-y-2.5">
          {data.map((item, idx) => {
            const pct = Math.max(2, Math.round((Math.abs(item.value) / maxVal) * 100));
            return (
              <div key={`${item.label}-${idx}`} className="space-y-1">
                <div className="flex items-center justify-between gap-2 text-[12px]">
                  <span className="font-medium text-neutral-800 truncate">{item.label}</span>
                  <span className="font-mono tabular-nums font-semibold text-neutral-900 shrink-0">
                    {item.value.toLocaleString('id-ID')}
                  </span>
                </div>
                <div className="w-full h-2.5 rounded-sm bg-neutral-200/70 overflow-hidden">
                  <div
                    className="h-full rounded-sm transition-all"
                    style={{
                      width: `${pct}%`,
                      backgroundColor: CHART_PALETTE[idx % CHART_PALETTE.length],
                    }}
                  />
                </div>
              </div>
            );
          })}
        </div>
      )}

      {chart.type === 'line' && (
        <div className="p-4 rounded-lg border border-neutral-200/80 bg-[var(--surface-panel)]">
          <svg
            viewBox="0 0 560 220"
            className="w-full h-auto"
            role="img"
            aria-label={chart.title}
          >
            {[0, 0.25, 0.5, 0.75, 1].map((t) => {
              const y = 180 - t * 145;
              return (
                <g key={t}>
                  <line
                    x1="44"
                    y1={y}
                    x2="540"
                    y2={y}
                    stroke="#E5E7EB"
                    strokeDasharray="3 3"
                  />
                  <text
                    x="38"
                    y={y + 3}
                    textAnchor="end"
                    fontSize="9.5"
                    fill="#6B7280"
                    fontFamily="monospace"
                  >
                    {Math.round(maxVal * t).toLocaleString('id-ID')}
                  </text>
                </g>
              );
            })}
            <polyline
              fill="none"
              stroke="#4F46E5"
              strokeWidth="2.4"
              strokeLinejoin="round"
              strokeLinecap="round"
              points={data
                .map((d, i) => {
                  const x =
                    data.length === 1
                      ? 290
                      : 54 + (i / (data.length - 1)) * 476;
                  const y = 180 - (Math.max(0, d.value) / maxVal) * 145;
                  return `${x},${y}`;
                })
                .join(' ')}
            />
            {data.map((d, i) => {
              const x =
                data.length === 1 ? 290 : 54 + (i / (data.length - 1)) * 476;
              const y = 180 - (Math.max(0, d.value) / maxVal) * 145;
              return (
                <g key={`${d.label}-${i}`}>
                  <circle cx={x} cy={y} r="4" fill="#4F46E5" stroke="#FFFFFF" strokeWidth="1.5" />
                  <text
                    x={x}
                    y="202"
                    textAnchor="middle"
                    fontSize="9"
                    fill="#4B5563"
                  >
                    {d.label.slice(0, 9)}
                  </text>
                </g>
              );
            })}
          </svg>
        </div>
      )}

      {chart.type === 'pie' && (
        <div className="p-4 rounded-lg border border-neutral-200/80 bg-[var(--surface-panel)] flex flex-col sm:flex-row items-center gap-6">
          <svg
            viewBox="0 0 200 200"
            className="w-44 h-44 shrink-0"
            role="img"
            aria-label={chart.title}
          >
            {pieSlices.map((s, idx) => (
              <path
                key={`${s.label}-${idx}`}
                d={s.path}
                fill={s.color}
                stroke="#FFFFFF"
                strokeWidth="1.5"
              />
            ))}
          </svg>
          <div className="flex-1 min-w-0 w-full space-y-1.5">
            {pieSlices.map((s, idx) => (
              <div
                key={`${s.label}-${idx}`}
                className="flex items-center justify-between gap-2 text-[12px]"
              >
                <span className="inline-flex items-center gap-2 min-w-0">
                  <span
                    className="w-2.5 h-2.5 rounded-xs shrink-0"
                    style={{ backgroundColor: s.color }}
                  />
                  <span className="truncate text-neutral-800">{s.label}</span>
                </span>
                <span className="font-mono tabular-nums text-neutral-700 shrink-0">
                  {s.value.toLocaleString('id-ID')} ({(s.share * 100).toFixed(1)}%)
                </span>
              </div>
            ))}
          </div>
        </div>
      )}
    </div>
  );
};

// ---------------------------------------------------------------------------
// 2. Formula Inspector, Auditing & 13-Category Compatibility Report Panel
// ---------------------------------------------------------------------------

interface AiFormulaInspectorPanelProps {
  dataset?: AiDataset;
  formulaAudit?: FormulaAuditReport;
  compatibilityReport?: FormulaCompatibilityReport;
  onRepairFormulas?: () => void;
  onRunCompatibilityTest?: () => void;
}

export const AiFormulaInspectorPanel: React.FC<AiFormulaInspectorPanelProps> = ({
  dataset,
  formulaAudit,
  compatibilityReport,
  onRepairFormulas,
  onRunCompatibilityTest,
}) => {
  const audit = formulaAudit ?? dataset?.formulaAudit;
  const hasActiveFormulas = Boolean(audit && audit.totalFormulas > 0);
  const showAuditSection = hasActiveFormulas || !compatibilityReport;

  return (
    <div
      data-testid="ai-formula-panel"
      className="flex-1 overflow-y-auto subtle-scroll p-4 sm:p-5 bg-white space-y-5"
    >
      {/* Active Workbook Formulas & Dependency Audit */}
      {showAuditSection && (
        <div className="space-y-2.5">
          <div className="flex flex-wrap items-center justify-between gap-2">
            <div className="flex items-center gap-2">
              <FunctionSquare className="w-4 h-4 text-indigo-600" />
              <h3 className="text-[13px] font-semibold text-neutral-950">
                Audit & Dependensi Rumus Excel Aktif
              </h3>
            </div>
            <div className="flex items-center gap-1.5">
              {audit && audit.errorCount > 0 && onRepairFormulas && (
                <button
                  type="button"
                  onClick={onRepairFormulas}
                  className="saas-btn-primary h-7 px-2.5 rounded-md inline-flex items-center gap-1.5 text-[11.5px] font-medium"
                >
                  <Wrench className="w-3.5 h-3.5" />
                  <span>Perbaiki {audit.errorCount} Error (IFERROR)</span>
                </button>
              )}
              {onRunCompatibilityTest && (
                <button
                  type="button"
                  onClick={onRunCompatibilityTest}
                  className="saas-btn-secondary h-7 px-2.5 rounded-md inline-flex items-center gap-1.5 text-[11.5px] font-medium"
                >
                  <FlaskConical className="w-3.5 h-3.5 text-indigo-600" />
                  <span>Uji 13 Kategori Excel</span>
                </button>
              )}
            </div>
          </div>

          {audit && audit.totalFormulas > 0 ? (
            <>
              <div
                className={`p-3 rounded-lg border text-[12px] ${
                  audit.errorCount > 0 || audit.unsupportedFunctions.length > 0
                    ? 'bg-amber-50/70 border-amber-200/80 text-amber-950'
                    : 'bg-emerald-50/70 border-emerald-200/80 text-emerald-950'
                }`}
              >
                <div className="font-semibold flex items-center gap-1.5">
                  {audit.errorCount > 0 ? (
                    <AlertTriangle className="w-3.5 h-3.5 shrink-0" />
                  ) : (
                    <CheckCircle2 className="w-3.5 h-3.5 shrink-0" />
                  )}
                  <span>{audit.summary}</span>
                </div>
                {audit.unsupportedFunctions.length > 0 && (
                  <ul className="mt-1.5 list-disc pl-4 space-y-0.5 text-[11.5px]">
                    {audit.unsupportedFunctions.map((u, idx) => (
                      <li key={idx}>
                        <strong>{u.name}</strong> (sel {u.cell}): {u.alternative}
                      </li>
                    ))}
                  </ul>
                )}
              </div>

              <div className="border border-neutral-200/80 rounded-lg overflow-x-auto">
                <table className="w-full border-collapse text-left text-[11.5px]">
                  <thead className="saas-thead-gradient border-b border-neutral-200">
                    <tr>
                      <th className="py-1.5 px-2.5 font-semibold text-neutral-700">Sel</th>
                      <th className="py-1.5 px-2.5 font-semibold text-neutral-700">Kolom</th>
                      <th className="py-1.5 px-2.5 font-semibold text-neutral-700">Rumus Excel</th>
                      <th className="py-1.5 px-2.5 font-semibold text-neutral-700">Hasil</th>
                      <th className="py-1.5 px-2.5 font-semibold text-neutral-700">Referensi</th>
                    </tr>
                  </thead>
                  <tbody>
                    {audit.entries.slice(0, 60).map((entry, idx) => (
                      <tr
                        key={`${entry.address}-${idx}`}
                        className={`border-b border-neutral-200/60 last:border-b-0 ${
                          entry.error ? 'bg-rose-50/70' : idx % 2 === 0 ? 'bg-white' : 'bg-[#F8FAFF]'
                        }`}
                      >
                        <td className="py-1.5 px-2.5 font-mono font-semibold text-neutral-700">
                          {entry.address}
                        </td>
                        <td className="py-1.5 px-2.5 text-neutral-700 whitespace-nowrap">
                          {entry.colName}
                        </td>
                        <td className="py-1.5 px-2.5 font-mono text-indigo-700 max-w-[240px] truncate" title={entry.formula}>
                          {entry.formula}
                        </td>
                        <td
                          className={`py-1.5 px-2.5 font-mono font-semibold whitespace-nowrap ${
                            entry.error ? 'text-rose-700' : 'text-neutral-900'
                          }`}
                        >
                          {typeof entry.value === 'number'
                            ? entry.value.toLocaleString('id-ID')
                            : String(entry.value)}
                        </td>
                        <td className="py-1.5 px-2.5 font-mono text-[11px] text-neutral-500">
                          {entry.precedents && entry.precedents.length > 0
                            ? entry.precedents.join(', ')
                            : '—'}
                        </td>
                      </tr>
                    ))}
                  </tbody>
                </table>
              </div>
            </>
          ) : (
            <div className="p-3.5 rounded-lg border border-neutral-200/80 bg-[var(--surface-panel)] text-[12px] text-neutral-600">
              Tabel ini belum memiliki rumus sel aktif. Klik sel mana saja pada tab <strong>Tabel</strong> lalu ketik rumus Excel di <strong>Formula Bar (fx)</strong> (mis. <code className="font-mono text-indigo-700">=B2*C2</code>), atau berikan perintah seperti <em>&ldquo;Buat Pivot Table berdasarkan Brand&rdquo;</em> atau <em>&ldquo;Hitung hari kerja antara dua tanggal&rdquo;</em>.
            </div>
          )}
        </div>
      )}

      {/* 13-Category Live Compatibility Benchmark Report */}
      {compatibilityReport && (
        <div
          data-testid="ai-compatibility-report"
          className={`space-y-3 ${showAuditSection ? 'pt-2 border-t border-neutral-200/80' : ''}`}
        >
          <div className="flex flex-wrap items-start justify-between gap-2">
            <div className="min-w-0 flex-1">
              <div className="flex items-center gap-1.5">
                <FlaskConical className="w-4 h-4 text-indigo-600 shrink-0" />
                <h3 className="text-[13.5px] font-semibold text-neutral-950">
                  Laporan Uji Kompatibilitas 13 Kategori Rumus Excel
                </h3>
              </div>
              <p className="text-[11.5px] text-neutral-500 mt-1 leading-relaxed">
                Mesin: {compatibilityReport.engineName} ·{' '}
                <strong className="text-neutral-800">
                  {compatibilityReport.totalNativeFunctions + compatibilityReport.totalPluginFunctions}
                </strong>{' '}
                fungsi aktif ({compatibilityReport.totalNativeFunctions} native +{' '}
                {compatibilityReport.totalPluginFunctions} plugin Excel 365/Database) ·{' '}
                <span className="text-emerald-700 font-medium">
                  {compatibilityReport.passedCount} uji lulus
                </span>{' '}
                ·{' '}
                <span className="text-amber-700 font-medium">
                  {compatibilityReport.unsupportedCount} fungsi tidak didukung dilaporkan jujur
                </span>
              </p>
            </div>
            {!showAuditSection && onRunCompatibilityTest && (
              <button
                type="button"
                onClick={onRunCompatibilityTest}
                className="saas-btn-secondary h-7 px-2.5 rounded-md inline-flex items-center gap-1.5 text-[11.5px] font-medium shrink-0"
              >
                <FlaskConical className="w-3.5 h-3.5 text-indigo-600" />
                <span>Jalankan Ulang Uji</span>
              </button>
            )}
          </div>

          <div className="border border-neutral-200/80 rounded-lg overflow-hidden">
            <table className="w-full table-fixed border-collapse text-left text-[11px]">
              <thead className="saas-thead-gradient border-b border-neutral-200">
                <tr>
                  <th className="py-2 px-2.5 font-semibold text-neutral-700 w-[26%]">Kategori & Fungsi</th>
                  <th className="py-2 px-2 font-semibold text-neutral-700 w-[16%]">Status</th>
                  <th className="py-2 px-2.5 font-semibold text-neutral-700 w-[30%]">Rumus & Hasil Uji</th>
                  <th className="py-2 px-2.5 font-semibold text-neutral-700 w-[28%]">Catatan & Alternatif</th>
                </tr>
              </thead>
              <tbody>
                {compatibilityReport.items.map((item, idx) => (
                  <tr
                    key={`${item.category}-${item.functionName}-${idx}`}
                    className={`border-b border-neutral-200/60 last:border-b-0 align-top ${
                      item.status === 'unsupported'
                        ? 'bg-amber-50/45'
                        : idx % 2 === 0
                          ? 'bg-white'
                          : 'bg-[#F8FAFF]'
                    }`}
                  >
                    <td className="py-2 px-2.5">
                      <div className="font-semibold text-neutral-900 leading-snug break-words">
                        {item.category}
                      </div>
                      <div className="font-mono text-[10.5px] text-neutral-600 mt-0.5 break-words">
                        {item.functionName}
                      </div>
                    </td>
                    <td className="py-2 px-2">
                      <span
                        className={`inline-block px-1.5 py-0.5 rounded text-[10px] font-semibold leading-tight ${
                          item.status === 'supported'
                            ? 'bg-emerald-100 text-emerald-800'
                            : item.status === 'custom_plugin'
                              ? 'bg-indigo-100 text-indigo-800'
                              : 'bg-amber-100 text-amber-800'
                        }`}
                      >
                        {item.status === 'supported'
                          ? 'Didukung'
                          : item.status === 'custom_plugin'
                            ? 'Plugin 365'
                            : 'Belum Didukung'}
                      </span>
                    </td>
                    <td className="py-2 px-2.5">
                      <div
                        className="font-mono text-[10.5px] text-indigo-700 break-all leading-snug"
                        title={item.testFormula}
                      >
                        {item.testFormula}
                      </div>
                      <div className="font-mono text-[10.5px] font-semibold text-neutral-900 mt-1">
                        → {item.actualResult}
                      </div>
                    </td>
                    <td className="py-2 px-2.5 text-[10.5px] text-neutral-600 leading-snug break-words">
                      <div>{item.limitations}</div>
                      {item.alternative && item.alternative !== '-' && (
                        <div className="text-neutral-500 mt-0.5">
                          <span className="font-medium text-neutral-700">Alt:</span> {item.alternative}
                        </div>
                      )}
                    </td>
                  </tr>
                ))}
              </tbody>
            </table>
          </div>
        </div>
      )}
    </div>
  );
};
