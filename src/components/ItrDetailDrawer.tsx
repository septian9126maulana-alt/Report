import React, { useEffect, useState } from 'react';
import { X } from 'lucide-react';
import type { ITRRecord, StoreItem, TransferStatus } from '../types/transfer';

interface ItrDetailDrawerProps {
  record: ITRRecord | null;
  stores: StoreItem[];
  onClose: () => void;
  onSave: (id: string, patch: Partial<ITRRecord>) => Promise<void>;
}

export function ItrDetailDrawer({ record, stores, onClose, onSave }: ItrDetailDrawerProps) {
  const [form, setForm] = useState<Partial<ITRRecord>>({});
  const [saving, setSaving] = useState(false);

  useEffect(() => {
    if (record) {
      setForm({ ...record });
    }
  }, [record]);

  if (!record) return null;

  const handleSave = async (e: React.FormEvent) => {
    e.preventDefault();
    setSaving(true);
    try {
      await onSave(record.id, form);
      onClose();
    } finally {
      setSaving(false);
    }
  };

  const inputCls = 'saas-input w-full h-8 px-2.5 rounded-md text-[12.5px]';
  const textareaCls = 'saas-input w-full px-2.5 py-2 rounded-md text-[12.5px]';
  const labelCls = 'block text-[12px] font-medium text-neutral-600 mb-1';

  return (
    <div
      className="fixed inset-0 z-50 flex justify-end bg-neutral-950/35 backdrop-blur-[2px]"
      onClick={onClose}
    >
      <div
        role="dialog"
        aria-modal="true"
        aria-labelledby="detail-drawer-title"
        onClick={(e) => e.stopPropagation()}
        className="w-full max-w-xl bg-white h-full border-l border-neutral-200/90 shadow-2xl flex flex-col"
      >
        <div className="px-6 py-4 border-b border-neutral-200/80 flex items-start justify-between gap-4 shrink-0">
          <div className="min-w-0">
            <div className="flex items-center gap-2.5">
              <h2
                id="detail-drawer-title"
                className="text-[15px] font-semibold text-neutral-900 font-mono tabular-nums truncate"
              >
                {record.itrNumber}
              </h2>
              <span className="text-[12px] font-medium text-neutral-500 shrink-0">
                · {form.status ?? record.status}
              </span>
            </div>
            <p className="text-[12px] text-neutral-500 mt-0.5 truncate">
              {record.storeName || record.toWarehouse || 'Store Name belum ditentukan'}
            </p>
          </div>
          <button
            type="button"
            onClick={onClose}
            aria-label="Tutup detail dokumen"
            className="w-7 h-7 inline-flex items-center justify-center rounded-md text-neutral-400 hover:text-neutral-900 hover:bg-neutral-100 transition-colors shrink-0"
          >
            <X className="w-4 h-4" />
          </button>
        </div>

        <form onSubmit={handleSave} className="flex-1 overflow-y-auto px-6 py-5 space-y-6">
          {/* Section 1: Informasi Dokumen */}
          <section className="space-y-3.5">
            <h3 className="text-[12.5px] font-semibold text-neutral-900">
              Informasi Dokumen
            </h3>
            <div className="grid grid-cols-1 sm:grid-cols-2 gap-3.5">
              <div>
                <label className={labelCls}>ITR Status</label>
                <select
                  value={form.status ?? 'Open'}
                  onChange={(e) => setForm((p) => ({ ...p, status: e.target.value as TransferStatus }))}
                  className={`${inputCls} font-medium`}
                >
                  <option value="Open">Open (Belum TOut)</option>
                  <option value="TIn">TIn (Dalam Perjalanan)</option>
                  <option value="Closed">Closed (TIn Selesai)</option>
                  <option value="Cancel Y">Cancel Y (Dibatalkan)</option>
                </select>
              </div>
              <div>
                <label className={labelCls}>Brand</label>
                <input
                  type="text"
                  value={form.brand ?? ''}
                  onChange={(e) => setForm((p) => ({ ...p, brand: e.target.value }))}
                  className={inputCls}
                />
              </div>
            </div>

            <div>
              <label className={labelCls}>Store Name</label>
              <input
                type="text"
                list="drawer-store-list"
                value={form.storeName ?? ''}
                onChange={(e) => setForm((p) => ({ ...p, storeName: e.target.value }))}
                className={inputCls}
              />
              <datalist id="drawer-store-list">
                {stores.map((s) => (
                  <option key={s.id} value={s.warehouseName}>
                    {s.warehouseCode}
                  </option>
                ))}
              </datalist>
            </div>

            <div className="grid grid-cols-1 sm:grid-cols-2 gap-3.5">
              <div>
                <label className={labelCls}>Filter</label>
                <input
                  type="text"
                  value={form.filter ?? ''}
                  onChange={(e) => setForm((p) => ({ ...p, filter: e.target.value }))}
                  className={inputCls}
                />
              </div>
              <div>
                <label className={labelCls}>Prepare</label>
                <input
                  type="text"
                  value={form.prepare ?? ''}
                  onChange={(e) => setForm((p) => ({ ...p, prepare: e.target.value }))}
                  className={inputCls}
                />
              </div>
            </div>
          </section>

          {/* Section 2: Gudang & Jadwal */}
          <section className="pt-5 border-t border-neutral-100 space-y-3.5">
            <h3 className="text-[12.5px] font-semibold text-neutral-900">
              Gudang &amp; Jadwal
            </h3>
            <div className="grid grid-cols-1 sm:grid-cols-3 gap-3.5">
              <div>
                <label className={labelCls}>Date copy</label>
                <input
                  type="text"
                  value={form.dateCopy ?? ''}
                  onChange={(e) => setForm((p) => ({ ...p, dateCopy: e.target.value }))}
                  className={`${inputCls} font-mono tabular-nums`}
                />
              </div>
              <div>
                <label className={labelCls}>Date picking</label>
                <input
                  type="text"
                  value={form.datePicking ?? ''}
                  onChange={(e) => setForm((p) => ({ ...p, datePicking: e.target.value }))}
                  className={`${inputCls} font-mono tabular-nums`}
                />
              </div>
              <div>
                <label className={labelCls}>Posting Date</label>
                <input
                  type="text"
                  value={form.postingDate ?? ''}
                  onChange={(e) => setForm((p) => ({ ...p, postingDate: e.target.value }))}
                  className={`${inputCls} font-mono tabular-nums`}
                />
              </div>
            </div>

            <div className="grid grid-cols-1 sm:grid-cols-2 gap-3.5">
              <div>
                <label className={labelCls}>From WH</label>
                <input
                  type="text"
                  value={form.fromWarehouse ?? ''}
                  onChange={(e) => setForm((p) => ({ ...p, fromWarehouse: e.target.value }))}
                  className={`${inputCls} font-mono`}
                />
              </div>
              <div>
                <label className={labelCls}>To WH</label>
                <input
                  type="text"
                  value={form.toWarehouse ?? ''}
                  onChange={(e) => setForm((p) => ({ ...p, toWarehouse: e.target.value }))}
                  className={`${inputCls} font-mono`}
                />
              </div>
            </div>

            <div className="grid grid-cols-1 sm:grid-cols-2 gap-3.5">
              <div>
                <label className={labelCls}>ITR Qty</label>
                <input
                  type="number"
                  value={form.itrQty ?? 0}
                  onChange={(e) => setForm((p) => ({ ...p, itrQty: Number(e.target.value) }))}
                  className={`${inputCls} font-mono tabular-nums`}
                />
              </div>
              <div>
                <label className={labelCls}>Reason</label>
                <input
                  type="text"
                  value={form.reason ?? ''}
                  onChange={(e) => setForm((p) => ({ ...p, reason: e.target.value }))}
                  className={inputCls}
                />
              </div>
            </div>
          </section>

          {/* Section 3: Transfer Out (TOut) */}
          <section className="pt-5 border-t border-neutral-100 space-y-3.5">
            <h3 className="text-[12.5px] font-semibold text-amber-700">
              Transfer Out (TOut)
            </h3>
            <div className="grid grid-cols-1 sm:grid-cols-3 gap-3.5">
              <div>
                <label className={labelCls}>TO Number</label>
                <input
                  type="text"
                  value={form.toNumber ?? ''}
                  onChange={(e) => setForm((p) => ({ ...p, toNumber: e.target.value }))}
                  className={`${inputCls} font-mono tabular-nums`}
                />
              </div>
              <div>
                <label className={labelCls}>TO Date</label>
                <input
                  type="text"
                  value={form.tOutDate ?? ''}
                  onChange={(e) => setForm((p) => ({ ...p, tOutDate: e.target.value }))}
                  className={`${inputCls} font-mono tabular-nums`}
                />
              </div>
              <div>
                <label className={labelCls}>TO Qty</label>
                <input
                  type="number"
                  value={form.tOutQty ?? 0}
                  onChange={(e) => setForm((p) => ({ ...p, tOutQty: Number(e.target.value) }))}
                  className={`${inputCls} font-mono tabular-nums`}
                />
              </div>
            </div>
            <div className="grid grid-cols-1 sm:grid-cols-2 gap-3.5">
              <div>
                <label className={labelCls}>iReap TO Doc Number</label>
                <input
                  type="text"
                  value={form.iReapToDocNumber ?? ''}
                  onChange={(e) => setForm((p) => ({ ...p, iReapToDocNumber: e.target.value }))}
                  className={`${inputCls} font-mono`}
                />
              </div>
              <div>
                <label className={labelCls}>TO Status Cancel</label>
                <input
                  type="text"
                  value={form.toStatusCancel ?? ''}
                  onChange={(e) => setForm((p) => ({ ...p, toStatusCancel: e.target.value }))}
                  className={inputCls}
                />
              </div>
            </div>
          </section>

          {/* Section 4: Transfer In (TIn) */}
          <section className="pt-5 border-t border-neutral-100 space-y-3.5">
            <h3 className="text-[12.5px] font-semibold text-emerald-700">
              Transfer In (TIn)
            </h3>
            <div className="grid grid-cols-1 sm:grid-cols-3 gap-3.5">
              <div>
                <label className={labelCls}>TIn Number</label>
                <input
                  type="text"
                  value={form.tInNumber ?? ''}
                  onChange={(e) => setForm((p) => ({ ...p, tInNumber: e.target.value }))}
                  className={`${inputCls} font-mono tabular-nums`}
                />
              </div>
              <div>
                <label className={labelCls}>TIn Date</label>
                <input
                  type="text"
                  value={form.tInDate ?? ''}
                  onChange={(e) => setForm((p) => ({ ...p, tInDate: e.target.value }))}
                  className={`${inputCls} font-mono tabular-nums`}
                />
              </div>
              <div>
                <label className={labelCls}>TIn Qty</label>
                <input
                  type="number"
                  value={form.tInQty ?? 0}
                  onChange={(e) => setForm((p) => ({ ...p, tInQty: Number(e.target.value) }))}
                  className={`${inputCls} font-mono tabular-nums`}
                />
              </div>
            </div>
            <div className="grid grid-cols-1 sm:grid-cols-2 gap-3.5">
              <div>
                <label className={labelCls}>iReap TIn Doc Number</label>
                <input
                  type="text"
                  value={form.iReapTInDocNumber ?? ''}
                  onChange={(e) => setForm((p) => ({ ...p, iReapTInDocNumber: e.target.value }))}
                  className={`${inputCls} font-mono`}
                />
              </div>
              <div>
                <label className={labelCls}>TIn Status Cancel</label>
                <input
                  type="text"
                  value={form.tInStatusCancel ?? ''}
                  onChange={(e) => setForm((p) => ({ ...p, tInStatusCancel: e.target.value }))}
                  className={inputCls}
                />
              </div>
            </div>
          </section>

          {/* Section 5: Catatan */}
          <section className="pt-5 border-t border-neutral-100 space-y-3.5">
            <h3 className="text-[12.5px] font-semibold text-neutral-900">
              Catatan
            </h3>
            <div className="grid grid-cols-1 sm:grid-cols-2 gap-3.5">
              <div>
                <label className={labelCls}>ITR Remarks</label>
                <textarea
                  rows={2}
                  value={form.remarks ?? ''}
                  onChange={(e) => setForm((p) => ({ ...p, remarks: e.target.value }))}
                  className={textareaCls}
                />
              </div>
              <div>
                <label className={labelCls}>TO Remarks</label>
                <textarea
                  rows={2}
                  value={form.toRemarks ?? ''}
                  onChange={(e) => setForm((p) => ({ ...p, toRemarks: e.target.value }))}
                  className={textareaCls}
                />
              </div>
            </div>
          </section>
        </form>

        <div className="px-6 py-3.5 border-t border-neutral-200/80 bg-[var(--surface-panel)] flex items-center justify-end gap-2 shrink-0">
          <button
            type="button"
            onClick={onClose}
            className="saas-btn-secondary h-8 px-3.5 rounded-md text-[12.5px] font-medium"
          >
            Tutup
          </button>
          <button
            type="button"
            disabled={saving}
            onClick={handleSave}
            className="saas-btn-primary h-8 px-4 rounded-md text-[12.5px] font-medium disabled:opacity-50"
          >
            {saving ? 'Menyimpan...' : 'Simpan Perubahan'}
          </button>
        </div>
      </div>
    </div>
  );
}
