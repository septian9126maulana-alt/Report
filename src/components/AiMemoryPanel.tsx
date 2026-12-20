import React, { useMemo, useState } from 'react';
import {
  BookMarked,
  Brain,
  Check,
  Clock,
  Edit3,
  Play,
  Plus,
  Search,
  Sliders,
  Sparkles,
  Trash2,
  X,
} from 'lucide-react';
import type {
  AiLearnedPattern,
  AiPersistentMemory,
  AiSavedWorkflowFormat,
  AiUserPreferenceRule,
} from '../ai/types';

interface AiMemoryPanelProps {
  memory: AiPersistentMemory;
  onClose: () => void;
  onApplyFormat: (formatName: string) => void;
  onRenameFormat: (id: string, newName: string) => void;
  onDeleteFormat: (id: string) => void;
  onSavePatternAsFormat: (pattern: AiLearnedPattern, name: string) => void;
  onDeletePattern: (id: string) => void;
  onUpsertPreference: (
    rule: Omit<AiUserPreferenceRule, 'id' | 'createdAt'> & { id?: string }
  ) => void;
  onDeletePreference: (id: string) => void;
  onClearJobHistory: () => void;
}

type MemoryTab = 'formats' | 'preferences' | 'patterns' | 'history';

export const AiMemoryPanel: React.FC<AiMemoryPanelProps> = ({
  memory,
  onClose,
  onApplyFormat,
  onRenameFormat,
  onDeleteFormat,
  onSavePatternAsFormat,
  onDeletePattern,
  onUpsertPreference,
  onDeletePreference,
  onClearJobHistory,
}) => {
  const [activeTab, setActiveTab] = useState<MemoryTab>('formats');
  const [search, setSearch] = useState('');

  // Inline delete confirmation ID (never uses window.confirm)
  const [confirmDeleteId, setConfirmDeleteId] = useState<string | null>(null);
  const [confirmClearHistory, setConfirmClearHistory] = useState(false);

  // Format inline rename state
  const [editingFormatId, setEditingFormatId] = useState<string | null>(null);
  const [editingFormatName, setEditingFormatName] = useState('');

  // Pattern -> save as format state
  const [promotingPatternId, setPromotingPatternId] = useState<string | null>(null);
  const [promotingFormatName, setPromotingFormatName] = useState('');

  // Preference add / edit state
  const [prefFormOpen, setPrefFormOpen] = useState(false);
  const [editingPrefId, setEditingPrefId] = useState<string | undefined>(undefined);
  const [prefLabel, setPrefLabel] = useState('');
  const [prefInstruction, setPrefInstruction] = useState('');
  const [prefCategory, setPrefCategory] = useState<AiUserPreferenceRule['category']>('filter');

  const q = search.trim().toLowerCase();

  const filteredFormats = useMemo(
    () =>
      memory.savedFormats.filter(
        (f) =>
          !q ||
          f.name.toLowerCase().includes(q) ||
          f.description.toLowerCase().includes(q)
      ),
    [memory.savedFormats, q]
  );

  const filteredPreferences = useMemo(
    () =>
      memory.preferences.filter(
        (p) =>
          !q ||
          p.label.toLowerCase().includes(q) ||
          p.instruction.toLowerCase().includes(q)
      ),
    [memory.preferences, q]
  );

  const filteredPatterns = useMemo(
    () =>
      memory.learnedPatterns.filter(
        (p) => !q || p.label.toLowerCase().includes(q)
      ),
    [memory.learnedPatterns, q]
  );

  const filteredHistory = useMemo(
    () =>
      memory.jobHistory.filter(
        (h) =>
          !q ||
          h.prompt.toLowerCase().includes(q) ||
          h.summary.toLowerCase().includes(q)
      ),
    [memory.jobHistory, q]
  );

  const handleSubmitPref = (e: React.FormEvent) => {
    e.preventDefault();
    if (!prefLabel.trim() || !prefInstruction.trim()) return;
    onUpsertPreference({
      id: editingPrefId,
      label: prefLabel.trim(),
      instruction: prefInstruction.trim(),
      category: prefCategory,
      enabled: true,
    });
    setPrefLabel('');
    setPrefInstruction('');
    setEditingPrefId(undefined);
    setPrefFormOpen(false);
  };

  const startEditPref = (pref: AiUserPreferenceRule) => {
    setEditingPrefId(pref.id);
    setPrefLabel(pref.label);
    setPrefInstruction(pref.instruction);
    setPrefCategory(pref.category);
    setPrefFormOpen(true);
  };

  const handleRenameSubmit = (e: React.FormEvent, fmt: AiSavedWorkflowFormat) => {
    e.preventDefault();
    if (editingFormatName.trim()) {
      onRenameFormat(fmt.id, editingFormatName.trim());
    }
    setEditingFormatId(null);
    setEditingFormatName('');
  };

  const handlePromotePattern = (e: React.FormEvent, pat: AiLearnedPattern) => {
    e.preventDefault();
    if (promotingFormatName.trim()) {
      onSavePatternAsFormat(pat, promotingFormatName.trim());
    }
    setPromotingPatternId(null);
    setPromotingFormatName('');
  };

  return (
    <div
      role="dialog"
      aria-modal="true"
      aria-label="Manajemen Memori AI"
      data-testid="ai-memory-panel"
      className="fixed inset-0 z-50 flex justify-end bg-neutral-950/25 backdrop-blur-[1px]"
      onClick={(e) => {
        if (e.target === e.currentTarget) onClose();
      }}
    >
      <div className="w-full max-w-lg bg-white h-full border-l border-neutral-200/90 shadow-2xl flex flex-col overflow-hidden">
        {/* Header */}
        <div className="px-5 py-4 border-b border-neutral-200/80 bg-[var(--surface-panel)] flex items-start justify-between gap-3 shrink-0">
          <div className="flex items-center gap-2.5">
            <div className="w-8 h-8 rounded-lg bg-neutral-900 text-white flex items-center justify-center shrink-0">
              <Brain className="w-4 h-4" />
            </div>
            <div>
              <h2 className="text-[14.5px] font-semibold text-neutral-950 tracking-tight">
                Memori Pintar AI
              </h2>
              <p className="text-[11.5px] text-neutral-500">
                Kelola format kerja tersimpan, preferensi aturan, pola otomatis, dan riwayat pekerjaan.
              </p>
            </div>
          </div>
          <button
            type="button"
            onClick={onClose}
            aria-label="Tutup panel memori"
            className="saas-btn-ghost h-8 w-8 rounded-md inline-flex items-center justify-center shrink-0"
          >
            <X className="w-4 h-4" />
          </button>
        </div>

        {/* Search + Tabs */}
        <div className="px-5 pt-3 pb-2.5 border-b border-neutral-200/75 bg-white space-y-2.5 shrink-0">
          <div className="relative">
            <Search className="w-3.5 h-3.5 text-neutral-400 absolute left-2.5 top-1/2 -translate-y-1/2 pointer-events-none" />
            <input
              type="text"
              value={search}
              onChange={(e) => setSearch(e.target.value)}
              placeholder="Cari format, preferensi, pola, atau riwayat..."
              aria-label="Cari di memori AI"
              className="saas-input w-full h-8 pl-8 pr-3 rounded-md text-[12.5px]"
            />
          </div>

          <div className="grid grid-cols-4 gap-1 p-0.5 rounded-lg bg-neutral-100 border border-neutral-200/70">
            {(
              [
                { id: 'formats', label: 'Format', count: memory.savedFormats.length, Icon: BookMarked },
                { id: 'preferences', label: 'Aturan', count: memory.preferences.length, Icon: Sliders },
                { id: 'patterns', label: 'Pola', count: memory.learnedPatterns.length, Icon: Sparkles },
                { id: 'history', label: 'Riwayat', count: memory.jobHistory.length, Icon: Clock },
              ] as const
            ).map(({ id, label, count, Icon }) => (
              <button
                key={id}
                type="button"
                onClick={() => {
                  setActiveTab(id);
                  setConfirmDeleteId(null);
                  setConfirmClearHistory(false);
                }}
                className={`py-1.5 px-1.5 rounded-md text-[11.5px] font-medium inline-flex items-center justify-center gap-1 transition-colors ${
                  activeTab === id
                    ? 'bg-white text-neutral-950 shadow-xs'
                    : 'text-neutral-500 hover:text-neutral-900'
                }`}
              >
                <Icon className="w-3 h-3 shrink-0" />
                <span>{label}</span>
                <span className="font-mono text-[10px] text-neutral-400">({count})</span>
              </button>
            ))}
          </div>
        </div>

        {/* Body */}
        <div className="flex-1 overflow-y-auto subtle-scroll p-5 space-y-3 bg-white">
          {/* TAB 1: SAVED FORMATS */}
          {activeTab === 'formats' && (
            <>
              {filteredFormats.length === 0 ? (
                <div className="p-6 rounded-lg border border-dashed border-neutral-200 text-center space-y-1.5">
                  <div className="text-[13px] font-medium text-neutral-700">
                    Belum ada format kerja tersimpan
                  </div>
                  <p className="text-[12px] text-neutral-500 leading-relaxed">
                    Setelah menjalankan pekerjaan, ketik “Simpan format penggabungan ini sebagai format rekap bulanan” atau klik tombol Simpan Format di panel hasil.
                  </p>
                </div>
              ) : (
                filteredFormats.map((fmt) => (
                  <div
                    key={fmt.id}
                    className="p-3.5 rounded-lg border border-neutral-200/90 bg-[var(--surface-panel)] space-y-2"
                  >
                    {editingFormatId === fmt.id ? (
                      <form
                        onSubmit={(e) => handleRenameSubmit(e, fmt)}
                        className="flex items-center gap-2"
                      >
                        <input
                          type="text"
                          value={editingFormatName}
                          onChange={(e) => setEditingFormatName(e.target.value)}
                          aria-label="Ubah nama format"
                          className="saas-input flex-1 h-7 px-2 rounded text-[12.5px]"
                          autoFocus
                        />
                        <button
                          type="submit"
                          className="saas-btn-primary h-7 px-2.5 rounded text-[11.5px] font-medium"
                        >
                          Simpan
                        </button>
                        <button
                          type="button"
                          onClick={() => setEditingFormatId(null)}
                          className="saas-btn-ghost h-7 px-2 rounded text-[11.5px]"
                        >
                          Batal
                        </button>
                      </form>
                    ) : (
                      <div className="flex items-start justify-between gap-2">
                        <div className="min-w-0">
                          <div className="text-[13px] font-semibold text-neutral-900 truncate">
                            {fmt.name}
                          </div>
                          <div className="text-[11.5px] text-neutral-500 mt-0.5 line-clamp-2">
                            {fmt.description}
                          </div>
                        </div>
                        <span className="text-[10.5px] font-mono text-neutral-400 shrink-0">
                          {fmt.usageCount}x dipakai
                        </span>
                      </div>
                    )}

                    <div className="flex items-center justify-between gap-2 pt-1 border-t border-neutral-200/70">
                      <span className="text-[11px] text-neutral-500 font-mono">
                        {fmt.steps.length} langkah otomatis
                      </span>

                      {confirmDeleteId === fmt.id ? (
                        <div className="flex items-center gap-1.5">
                          <span className="text-[11px] text-rose-700 font-medium">Hapus format?</span>
                          <button
                            type="button"
                            onClick={() => {
                              onDeleteFormat(fmt.id);
                              setConfirmDeleteId(null);
                            }}
                            className="h-6 px-2 rounded bg-rose-600 text-white text-[11px] font-medium hover:bg-rose-700"
                          >
                            Ya, Hapus
                          </button>
                          <button
                            type="button"
                            onClick={() => setConfirmDeleteId(null)}
                            className="saas-btn-ghost h-6 px-2 rounded text-[11px]"
                          >
                            Batal
                          </button>
                        </div>
                      ) : (
                        <div className="flex items-center gap-1">
                          <button
                            type="button"
                            onClick={() => {
                              onApplyFormat(fmt.name);
                              onClose();
                            }}
                            className="saas-btn-primary h-7 px-2.5 rounded-md inline-flex items-center gap-1 text-[11.5px] font-medium"
                          >
                            <Play className="w-3 h-3" />
                            <span>Pakai</span>
                          </button>
                          <button
                            type="button"
                            onClick={() => {
                              setEditingFormatId(fmt.id);
                              setEditingFormatName(fmt.name);
                            }}
                            aria-label={`Ubah nama ${fmt.name}`}
                            className="saas-btn-ghost h-7 w-7 rounded-md inline-flex items-center justify-center"
                          >
                            <Edit3 className="w-3.5 h-3.5" />
                          </button>
                          <button
                            type="button"
                            onClick={() => setConfirmDeleteId(fmt.id)}
                            aria-label={`Hapus format ${fmt.name}`}
                            className="saas-btn-ghost h-7 w-7 rounded-md inline-flex items-center justify-center hover:text-rose-600"
                          >
                            <Trash2 className="w-3.5 h-3.5" />
                          </button>
                        </div>
                      )}
                    </div>
                  </div>
                ))
              )}
            </>
          )}

          {/* TAB 2: PREFERENCES & RULES */}
          {activeTab === 'preferences' && (
            <div className="space-y-3">
              <div className="flex items-center justify-between gap-2">
                <span className="text-[12px] text-neutral-500">
                  Aturan aktif akan diterapkan otomatis saat AI mengolah data baru.
                </span>
                <button
                  type="button"
                  onClick={() => {
                    setEditingPrefId(undefined);
                    setPrefLabel('');
                    setPrefInstruction('');
                    setPrefCategory('filter');
                    setPrefFormOpen((p) => !p);
                  }}
                  className="saas-btn-primary h-7 px-2.5 rounded-md inline-flex items-center gap-1 text-[11.5px] font-medium shrink-0"
                >
                  <Plus className="w-3.5 h-3.5" />
                  <span>Tambah Aturan</span>
                </button>
              </div>

              {prefFormOpen && (
                <form
                  onSubmit={handleSubmitPref}
                  className="p-3.5 rounded-lg border border-indigo-200 bg-indigo-50/30 space-y-2.5"
                >
                  <input
                    type="text"
                    value={prefLabel}
                    onChange={(e) => setPrefLabel(e.target.value)}
                    placeholder="Nama aturan (mis. Abaikan barang tidak aktif)"
                    aria-label="Nama aturan preferensi"
                    className="saas-input w-full h-8 px-2.5 rounded-md text-[12.5px] bg-white"
                    autoFocus
                  />
                  <textarea
                    rows={2}
                    value={prefInstruction}
                    onChange={(e) => setPrefInstruction(e.target.value)}
                    placeholder="Instruksi khusus (mis. Jangan masukkan barang yang statusnya tidak aktif saat menggabungkan data)"
                    aria-label="Instruksi aturan preferensi"
                    className="saas-input w-full px-2.5 py-2 rounded-md text-[12.5px] bg-white resize-none"
                  />
                  <div className="flex items-center justify-between gap-2">
                    <select
                      value={prefCategory}
                      onChange={(e) =>
                        setPrefCategory(e.target.value as AiUserPreferenceRule['category'])
                      }
                      aria-label="Kategori aturan"
                      className="saas-input h-7 px-2 rounded-md text-[12px] bg-white"
                    >
                      <option value="filter">Filter Data</option>
                      <option value="format">Format Laporan</option>
                      <option value="mapping">Pemetaan Kolom</option>
                      <option value="general">Umum</option>
                    </select>
                    <div className="flex items-center gap-1.5">
                      <button
                        type="button"
                        onClick={() => setPrefFormOpen(false)}
                        className="saas-btn-ghost h-7 px-2.5 rounded text-[12px]"
                      >
                        Batal
                      </button>
                      <button
                        type="submit"
                        className="saas-btn-primary h-7 px-3 rounded text-[12px] font-medium inline-flex items-center gap-1"
                      >
                        <Check className="w-3.5 h-3.5" />
                        <span>Simpan</span>
                      </button>
                    </div>
                  </div>
                </form>
              )}

              {/* Quick 1-click presets if list is empty */}
              {memory.preferences.length === 0 && !prefFormOpen && (
                <div className="p-3.5 rounded-lg border border-dashed border-neutral-200 space-y-2">
                  <div className="text-[12px] font-medium text-neutral-700">
                    Saran aturan cepat (klik untuk menambahkan):
                  </div>
                  <div className="flex flex-col gap-1.5">
                    <button
                      type="button"
                      onClick={() =>
                        onUpsertPreference({
                          label: 'Keluarkan barang tidak aktif',
                          instruction:
                            'Jangan masukkan barang yang statusnya sudah tidak aktif / nonaktif saat menggabungkan data.',
                          category: 'filter',
                          enabled: true,
                        })
                      }
                      className="text-left px-3 py-2 rounded-md border border-neutral-200 hover:bg-neutral-50 text-[12px] text-neutral-700"
                    >
                      + Keluarkan barang berstatus tidak aktif secara otomatis
                    </button>
                    <button
                      type="button"
                      onClick={() =>
                        onUpsertPreference({
                          label: 'Selalu tambahkan Grand Total',
                          instruction:
                            'Selalu tambahkan baris Grand Total di bagian bawah pada hasil penggabungan dan penjumlahan.',
                          category: 'format',
                          enabled: true,
                        })
                      }
                      className="text-left px-3 py-2 rounded-md border border-neutral-200 hover:bg-neutral-50 text-[12px] text-neutral-700"
                    >
                      + Selalu tambahkan baris Grand Total di bagian bawah
                    </button>
                  </div>
                </div>
              )}

              {filteredPreferences.map((pref) => (
                <div
                  key={pref.id}
                  className="p-3 rounded-lg border border-neutral-200/90 bg-[var(--surface-panel)] space-y-2"
                >
                  <div className="flex items-start justify-between gap-2">
                    <div className="min-w-0">
                      <div className="flex items-center gap-2">
                        <span className="text-[13px] font-semibold text-neutral-900">
                          {pref.label}
                        </span>
                        <span
                          className={`text-[10.5px] font-medium px-1.5 py-0.5 rounded ${
                            pref.enabled
                              ? 'bg-emerald-50 text-emerald-700'
                              : 'bg-neutral-100 text-neutral-500'
                          }`}
                        >
                          {pref.enabled ? 'Aktif' : 'Nonaktif'}
                        </span>
                      </div>
                      <p className="text-[12px] text-neutral-600 mt-0.5">{pref.instruction}</p>
                    </div>
                  </div>
                  <div className="flex items-center justify-between pt-1 border-t border-neutral-200/70">
                    <button
                      type="button"
                      onClick={() =>
                        onUpsertPreference({
                          id: pref.id,
                          label: pref.label,
                          instruction: pref.instruction,
                          category: pref.category,
                          enabled: !pref.enabled,
                        })
                      }
                      className="saas-btn-secondary h-6 px-2 rounded text-[11px] font-medium"
                    >
                      {pref.enabled ? 'Nonaktifkan' : 'Aktifkan'}
                    </button>

                    {confirmDeleteId === pref.id ? (
                      <div className="flex items-center gap-1.5">
                        <span className="text-[11px] text-rose-700">Hapus aturan?</span>
                        <button
                          type="button"
                          onClick={() => {
                            onDeletePreference(pref.id);
                            setConfirmDeleteId(null);
                          }}
                          className="h-6 px-2 rounded bg-rose-600 text-white text-[11px] font-medium"
                        >
                          Ya
                        </button>
                        <button
                          type="button"
                          onClick={() => setConfirmDeleteId(null)}
                          className="saas-btn-ghost h-6 px-2 rounded text-[11px]"
                        >
                          Batal
                        </button>
                      </div>
                    ) : (
                      <div className="flex items-center gap-1">
                        <button
                          type="button"
                          onClick={() => startEditPref(pref)}
                          aria-label={`Edit aturan ${pref.label}`}
                          className="saas-btn-ghost h-6 w-6 rounded inline-flex items-center justify-center"
                        >
                          <Edit3 className="w-3 h-3" />
                        </button>
                        <button
                          type="button"
                          onClick={() => setConfirmDeleteId(pref.id)}
                          aria-label={`Hapus aturan ${pref.label}`}
                          className="saas-btn-ghost h-6 w-6 rounded inline-flex items-center justify-center hover:text-rose-600"
                        >
                          <Trash2 className="w-3 h-3" />
                        </button>
                      </div>
                    )}
                  </div>
                </div>
              ))}
            </div>
          )}

          {/* TAB 3: LEARNED PATTERNS */}
          {activeTab === 'patterns' && (
            <div className="space-y-2.5">
              <p className="text-[12px] text-neutral-500">
                AI mempelajari alur kerja yang sering Anda jalankan. Ketik “Gabungkan kedua file ini seperti biasanya” untuk langsung menerapkan pola teratas.
              </p>
              {filteredPatterns.length === 0 ? (
                <div className="p-6 rounded-lg border border-dashed border-neutral-200 text-center text-[12.5px] text-neutral-500">
                  Belum ada pola kerja yang tercatat. Jalankan beberapa perintah terlebih dahulu.
                </div>
              ) : (
                filteredPatterns.map((pat, idx) => (
                  <div
                    key={pat.id}
                    className="p-3 rounded-lg border border-neutral-200/90 bg-[var(--surface-panel)] space-y-2"
                  >
                    <div className="flex items-start justify-between gap-2">
                      <div className="min-w-0">
                        <div className="flex items-center gap-1.5">
                          {idx === 0 && (
                            <span className="text-[10px] font-semibold px-1.5 py-0.5 rounded bg-indigo-50 text-indigo-700">
                              Favorit
                            </span>
                          )}
                          <span className="text-[12.5px] font-medium text-neutral-900 line-clamp-2">
                            {pat.label}
                          </span>
                        </div>
                      </div>
                      <span className="font-mono text-[11px] text-neutral-400 shrink-0">
                        {pat.count}x
                      </span>
                    </div>

                    {promotingPatternId === pat.id ? (
                      <form
                        onSubmit={(e) => handlePromotePattern(e, pat)}
                        className="flex items-center gap-1.5 pt-1"
                      >
                        <input
                          type="text"
                          value={promotingFormatName}
                          onChange={(e) => setPromotingFormatName(e.target.value)}
                          placeholder="Nama format baru..."
                          className="saas-input flex-1 h-7 px-2 rounded text-[12px]"
                          autoFocus
                        />
                        <button
                          type="submit"
                          className="saas-btn-primary h-7 px-2.5 rounded text-[11.5px]"
                        >
                          Simpan
                        </button>
                        <button
                          type="button"
                          onClick={() => setPromotingPatternId(null)}
                          className="saas-btn-ghost h-7 px-2 rounded text-[11.5px]"
                        >
                          Batal
                        </button>
                      </form>
                    ) : (
                      <div className="flex items-center justify-between pt-1 border-t border-neutral-200/70">
                        <button
                          type="button"
                          onClick={() => {
                            setPromotingPatternId(pat.id);
                            setPromotingFormatName('Format Kerja Rutin');
                          }}
                          className="saas-btn-secondary h-6 px-2 rounded text-[11px] font-medium"
                        >
                          Simpan sebagai Format
                        </button>
                        {confirmDeleteId === pat.id ? (
                          <div className="flex items-center gap-1.5">
                            <button
                              type="button"
                              onClick={() => {
                                onDeletePattern(pat.id);
                                setConfirmDeleteId(null);
                              }}
                              className="h-6 px-2 rounded bg-rose-600 text-white text-[11px]"
                            >
                              Hapus
                            </button>
                            <button
                              type="button"
                              onClick={() => setConfirmDeleteId(null)}
                              className="saas-btn-ghost h-6 px-2 rounded text-[11px]"
                            >
                              Batal
                            </button>
                          </div>
                        ) : (
                          <button
                            type="button"
                            onClick={() => setConfirmDeleteId(pat.id)}
                            aria-label="Hapus pola"
                            className="saas-btn-ghost h-6 w-6 rounded inline-flex items-center justify-center hover:text-rose-600"
                          >
                            <Trash2 className="w-3 h-3" />
                          </button>
                        )}
                      </div>
                    )}
                  </div>
                ))
              )}
            </div>
          )}

          {/* TAB 4: JOB HISTORY */}
          {activeTab === 'history' && (
            <div className="space-y-2.5">
              {memory.jobHistory.length > 0 && (
                <div className="flex items-center justify-between">
                  <span className="text-[11.5px] text-neutral-500">
                    Menampilkan {filteredHistory.length} riwayat terbaru
                  </span>
                  {confirmClearHistory ? (
                    <div className="flex items-center gap-1.5">
                      <span className="text-[11px] text-rose-700 font-medium">Bersihkan semua?</span>
                      <button
                        type="button"
                        onClick={() => {
                          onClearJobHistory();
                          setConfirmClearHistory(false);
                        }}
                        className="h-6 px-2 rounded bg-rose-600 text-white text-[11px] font-medium"
                      >
                        Ya
                      </button>
                      <button
                        type="button"
                        onClick={() => setConfirmClearHistory(false)}
                        className="saas-btn-ghost h-6 px-2 rounded text-[11px]"
                      >
                        Batal
                      </button>
                    </div>
                  ) : (
                    <button
                      type="button"
                      onClick={() => setConfirmClearHistory(true)}
                      className="text-[11.5px] text-neutral-500 hover:text-rose-600 font-medium"
                    >
                      Bersihkan Riwayat
                    </button>
                  )}
                </div>
              )}

              {filteredHistory.length === 0 ? (
                <div className="p-6 rounded-lg border border-dashed border-neutral-200 text-center text-[12.5px] text-neutral-500">
                  Belum ada riwayat pekerjaan tersimpan.
                </div>
              ) : (
                filteredHistory.map((item) => (
                  <div
                    key={item.id}
                    className="p-3 rounded-lg border border-neutral-200/80 bg-[var(--surface-panel)] space-y-1"
                  >
                    <div className="flex items-center justify-between gap-2">
                      <span className="text-[12px] font-semibold text-neutral-900 truncate">
                        {item.prompt}
                      </span>
                      <span
                        className={`w-2 h-2 rounded-full shrink-0 ${
                          item.status === 'error'
                            ? 'bg-rose-500'
                            : item.status === 'partial'
                              ? 'bg-amber-500'
                              : 'bg-emerald-500'
                        }`}
                      />
                    </div>
                    <p className="text-[11.5px] text-neutral-600 line-clamp-2">{item.summary}</p>
                    <div className="text-[10.5px] font-mono text-neutral-400 flex items-center justify-between pt-0.5">
                      <span>
                        {item.processedRows} brs → {item.outputRows} brs
                      </span>
                      <span>
                        {new Date(item.timestamp).toLocaleString('id-ID', {
                          day: '2-digit',
                          month: 'short',
                          hour: '2-digit',
                          minute: '2-digit',
                        })}
                      </span>
                    </div>
                  </div>
                ))
              )}
            </div>
          )}
        </div>
      </div>
    </div>
  );
};
