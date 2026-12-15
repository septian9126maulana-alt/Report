import React, { useEffect, useState } from 'react';
import { Plus, Table2, Trash2, X } from 'lucide-react';
import type { CustomColumnType, CustomNavGroup, CustomTableDef } from '../types/customization';
import type { CreateCustomTableInput } from '../contexts/ManualEditContext';

interface CreateCustomTableModalProps {
  open: boolean;
  groups: CustomNavGroup[];
  defaultGroupId?: string;
  onClose: () => void;
  onCreate: (input: CreateCustomTableInput) => CustomTableDef;
}

interface DraftColumn {
  id: string;
  label: string;
  type: CustomColumnType;
}

const STARTER_COLUMNS: Array<{ label: string; type: CustomColumnType }> = [
  { label: 'Kode', type: 'text' },
  { label: 'Nama Item', type: 'text' },
  { label: 'Qty', type: 'number' },
  { label: 'Status', type: 'status' },
  { label: 'Keterangan', type: 'text' },
];

export function CreateCustomTableModal({
  open,
  groups,
  defaultGroupId,
  onClose,
  onCreate,
}: CreateCustomTableModalProps) {
  const [label, setLabel] = useState('');
  const [subtitle, setSubtitle] = useState('');
  const [groupId, setGroupId] = useState(defaultGroupId || 'Laporan');
  const [columns, setColumns] = useState<DraftColumn[]>([]);
  const [error, setError] = useState('');

  useEffect(() => {
    if (!open) return;
    setLabel('');
    setSubtitle('');
    setGroupId(defaultGroupId || groups[1]?.id || groups[0]?.id || 'Laporan');
    setColumns(
      STARTER_COLUMNS.map((c, idx) => ({
        id: `draft-${idx}-${Date.now()}`,
        label: c.label,
        type: c.type,
      }))
    );
    setError('');
  }, [open, defaultGroupId, groups]);

  if (!open) return null;

  const handleAddColumn = () => {
    setColumns((prev) => [
      ...prev,
      {
        id: `draft-${prev.length}-${Date.now()}`,
        label: `Kolom ${prev.length + 1}`,
        type: 'text',
      },
    ]);
  };

  const handleRemoveColumn = (id: string) => {
    setColumns((prev) => (prev.length > 1 ? prev.filter((c) => c.id !== id) : prev));
  };

  const handleSubmit = (e: React.FormEvent) => {
    e.preventDefault();
    const cleanLabel = label.trim();
    if (!cleanLabel) {
      setError('Nama tabel / menu wajib diisi.');
      return;
    }
    const validCols = columns
      .map((c) => ({ label: c.label.trim(), type: c.type }))
      .filter((c) => c.label.length > 0);
    if (validCols.length === 0) {
      setError('Tambahkan minimal 1 kolom untuk tabel baru.');
      return;
    }
    onCreate({
      label: cleanLabel,
      subtitle: subtitle.trim() || 'Tabel spreadsheet kustom manual',
      groupId,
      columns: validCols,
    });
    onClose();
  };

  return (
    <div className="fixed inset-0 z-50 flex items-center justify-center bg-slate-900/45 p-4 backdrop-blur-[1px]">
      <div className="flex max-h-[88vh] w-full max-w-xl flex-col overflow-hidden rounded-xl border border-slate-200 bg-white shadow-2xl">
        <div className="flex items-center justify-between border-b border-slate-200 px-5 py-3.5">
          <div className="flex items-center gap-2.5">
            <div className="flex h-8 w-8 items-center justify-center rounded-lg bg-blue-50 text-blue-600">
              <Table2 className="h-4 w-4" />
            </div>
            <div>
              <h2 className="text-[14px] font-semibold text-slate-900">
                Tambah Tabel / Menu Manual Baru
              </h2>
              <p className="text-[11.5px] text-slate-500">
                Buat sheet spreadsheet kustom sendiri, otomatis tersedia di Sidebar &amp; Asisten AI
              </p>
            </div>
          </div>
          <button
            type="button"
            onClick={onClose}
            className="rounded-md p-1.5 text-slate-400 hover:bg-slate-100 hover:text-slate-700"
            aria-label="Tutup modal"
          >
            <X className="h-4 w-4" />
          </button>
        </div>

        <form onSubmit={handleSubmit} className="flex min-h-0 flex-1 flex-col">
          <div className="space-y-4 overflow-y-auto px-5 py-4">
            {error && (
              <div className="rounded-md border border-rose-200 bg-rose-50 px-3 py-2 text-[12px] text-rose-700">
                {error}
              </div>
            )}

            <div className="grid grid-cols-1 gap-3 sm:grid-cols-2">
              <div>
                <label className="mb-1 block text-[11.5px] font-medium text-slate-700">
                  Nama Menu / Tabel <span className="text-rose-500">*</span>
                </label>
                <input
                  type="text"
                  value={label}
                  onChange={(e) => {
                    setLabel(e.target.value);
                    setError('');
                  }}
                  placeholder="Mis. Stok Manual GPS / Retur Toko"
                  autoFocus
                  className="h-9 w-full rounded-md border border-slate-200 px-3 text-[13px] text-slate-900 placeholder:text-slate-400 focus:border-blue-500 focus:outline-none"
                />
              </div>
              <div>
                <label className="mb-1 block text-[11.5px] font-medium text-slate-700">
                  Grup Sidebar
                </label>
                <select
                  value={groupId}
                  onChange={(e) => setGroupId(e.target.value)}
                  className="h-9 w-full rounded-md border border-slate-200 bg-white px-2.5 text-[13px] text-slate-900 focus:border-blue-500 focus:outline-none"
                >
                  {groups.map((g) => (
                    <option key={g.id} value={g.id}>
                      {g.label}
                    </option>
                  ))}
                </select>
              </div>
            </div>

            <div>
              <label className="mb-1 block text-[11.5px] font-medium text-slate-700">
                Keterangan Singkat (Opsional)
              </label>
              <input
                type="text"
                value={subtitle}
                onChange={(e) => setSubtitle(e.target.value)}
                placeholder="Mis. Pencatatan manual stok harian per gudang"
                className="h-9 w-full rounded-md border border-slate-200 px-3 text-[13px] text-slate-900 placeholder:text-slate-400 focus:border-blue-500 focus:outline-none"
              />
            </div>

            <div>
              <div className="mb-2 flex items-center justify-between">
                <span className="text-[11.5px] font-medium text-slate-700">
                  Struktur Kolom ({columns.length} kolom)
                </span>
                <button
                  type="button"
                  onClick={handleAddColumn}
                  className="inline-flex items-center gap-1 rounded-md border border-blue-200 bg-blue-50 px-2.5 py-1 text-[11.5px] font-medium text-blue-700 hover:bg-blue-100"
                >
                  <Plus className="h-3.5 w-3.5" />
                  Tambah Kolom
                </button>
              </div>
              <div className="space-y-2 rounded-lg border border-slate-200 bg-slate-50/70 p-2.5">
                {columns.map((col, idx) => (
                  <div key={col.id} className="flex items-center gap-2">
                    <span className="w-5 text-center font-mono text-[11px] text-slate-400">
                      {idx + 1}
                    </span>
                    <input
                      type="text"
                      value={col.label}
                      onChange={(e) =>
                        setColumns((prev) =>
                          prev.map((c) => (c.id === col.id ? { ...c, label: e.target.value } : c))
                        )
                      }
                      placeholder="Nama kolom"
                      className="h-8 flex-1 rounded-md border border-slate-200 bg-white px-2.5 text-[12.5px] text-slate-900 focus:border-blue-500 focus:outline-none"
                    />
                    <select
                      value={col.type}
                      onChange={(e) =>
                        setColumns((prev) =>
                          prev.map((c) =>
                            c.id === col.id
                              ? { ...c, type: e.target.value as CustomColumnType }
                              : c
                          )
                        )
                      }
                      className="h-8 w-28 rounded-md border border-slate-200 bg-white px-2 text-[12px] text-slate-700 focus:border-blue-500 focus:outline-none"
                    >
                      <option value="text">Teks</option>
                      <option value="number">Angka</option>
                      <option value="decimal">Desimal</option>
                      <option value="date">Tanggal</option>
                      <option value="status">Status</option>
                    </select>
                    <button
                      type="button"
                      disabled={columns.length <= 1}
                      onClick={() => handleRemoveColumn(col.id)}
                      className="rounded-md p-1.5 text-slate-400 hover:bg-rose-50 hover:text-rose-600 disabled:opacity-30"
                      title="Hapus kolom"
                    >
                      <Trash2 className="h-3.5 w-3.5" />
                    </button>
                  </div>
                ))}
              </div>
            </div>
          </div>

          <div className="flex items-center justify-end gap-2 border-t border-slate-200 bg-slate-50 px-5 py-3">
            <button
              type="button"
              onClick={onClose}
              className="h-8 rounded-md border border-slate-200 bg-white px-3.5 text-[12.5px] font-medium text-slate-700 hover:bg-slate-50"
            >
              Batal
            </button>
            <button
              type="submit"
              className="inline-flex h-8 items-center gap-1.5 rounded-md bg-blue-600 px-4 text-[12.5px] font-medium text-white hover:bg-blue-700"
            >
              <Plus className="h-3.5 w-3.5" />
              Buat Tabel
            </button>
          </div>
        </form>
      </div>
    </div>
  );
}
