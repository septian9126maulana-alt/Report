import React, { useState } from 'react';
import { X } from 'lucide-react';
import type { ITRRecord, StoreItem, TransferStatus } from '../types/transfer';

interface CreateItrModalProps {
  open: boolean;
  stores: StoreItem[];
  targetLabel?: string;
  defaultFromWarehouse?: string;
  defaultFilter?: string;
  onClose: () => void;
  onCreate: (payload: Partial<ITRRecord>) => Promise<void>;
}

export function CreateItrModal({
  open,
  stores,
  targetLabel = 'ITR',
  defaultFromWarehouse = 'YRG10001',
  defaultFilter = 'YUNA REGULAR',
  onClose,
  onCreate,
}: CreateItrModalProps) {
  const today = new Date().toISOString().slice(0, 10);
  const [itrNumber, setItrNumber] = useState(`1933${String(Math.floor(10000 + Math.random() * 89999))}`);
  const [storeName, setStoreName] = useState(stores[0]?.warehouseName ?? '');
  const [toWarehouse, setToWarehouse] = useState(stores[0]?.warehouseCode ?? '');
  const [brand, setBrand] = useState('TIMBUK2');
  const [filter, setFilter] = useState(defaultFilter);
  const [prepare, setPrepare] = useState('');
  const [reason, setReason] = useState('Replenishment');
  const [fromWarehouse, setFromWarehouse] = useState(defaultFromWarehouse);
  const [itrQty, setItrQty] = useState('12');
  const [dueDate, setDueDate] = useState(today);
  const [status, setStatus] = useState<TransferStatus>('Open');
  const [remarks, setRemarks] = useState('');
  const [submitting, setSubmitting] = useState(false);
  const [error, setError] = useState('');

  if (!open) return null;

  const handleStoreChange = (val: string) => {
    setStoreName(val);
    const matched = stores.find(
      (s) =>
        s.warehouseName.toLowerCase() === val.toLowerCase() ||
        s.warehouseCode.toLowerCase() === val.toLowerCase()
    );
    if (matched) {
      setStoreName(matched.warehouseName);
      setToWarehouse(matched.warehouseCode);
    }
  };

  const handleSubmit = async (e: React.FormEvent) => {
    e.preventDefault();
    if (!itrNumber.trim()) {
      setError('ITR Number wajib diisi.');
      return;
    }
    setSubmitting(true);
    setError('');
    try {
      await onCreate({
        itrNumber: itrNumber.trim(),
        storeName: storeName.trim(),
        toWarehouse: toWarehouse.trim() || storeName.trim(),
        fromWarehouse: fromWarehouse.trim(),
        brand: brand.trim(),
        filter: filter.trim(),
        prepare: prepare.trim(),
        reason: reason.trim(),
        itrQty: Number(itrQty) || 0,
        dueDate,
        status,
        remarks: remarks.trim(),
      });
      onClose();
    } catch (err) {
      setError(err instanceof Error ? err.message : 'Gagal membuat ITR baru.');
    } finally {
      setSubmitting(false);
    }
  };

  const fieldCls = 'saas-input w-full h-8 px-2.5 rounded-md text-[12.5px]';
  const labelCls = 'block text-[12px] font-medium text-neutral-600 mb-1';

  return (
    <div
      className="fixed inset-0 z-50 flex items-center justify-center bg-neutral-950/35 backdrop-blur-[2px] p-4"
      onClick={onClose}
    >
      <div
        role="dialog"
        aria-modal="true"
        aria-labelledby="create-itr-title"
        onClick={(e) => e.stopPropagation()}
        className="bg-white rounded-xl border border-neutral-200/90 shadow-2xl w-full max-w-xl overflow-hidden"
      >
        <div className="px-6 py-4 border-b border-neutral-200/75 flex items-start justify-between gap-4">
          <div className="min-w-0">
            <h2 id="create-itr-title" className="text-[15px] font-semibold text-neutral-900 tracking-tight truncate">
              Buat Dokumen {targetLabel} Baru
            </h2>
            <p className="text-[12px] text-neutral-500 mt-0.5">
              Tambahkan permintaan transfer stok antar gudang ke tabel master {targetLabel}.
            </p>
          </div>
          <button
            type="button"
            onClick={onClose}
            aria-label={`Tutup modal Buat ${targetLabel} Baru`}
            className="w-7 h-7 inline-flex items-center justify-center rounded-md text-neutral-400 hover:text-neutral-900 hover:bg-neutral-100 transition-colors shrink-0"
          >
            <X className="w-4 h-4" />
          </button>
        </div>

        <form onSubmit={handleSubmit}>
          <div className="p-6 space-y-4 max-h-[75vh] overflow-y-auto">
            {error && (
              <div className="px-3.5 py-2.5 rounded-xl bg-rose-50 border border-rose-200 text-[12.5px] text-rose-700">
                {error}
              </div>
            )}

            <div className="grid grid-cols-1 sm:grid-cols-2 gap-4">
              <div>
                <label htmlFor="itr-number-input" className={labelCls}>
                  ITR Number <span className="text-rose-500">*</span>
                </label>
                <input
                  id="itr-number-input"
                  type="text"
                  required
                  value={itrNumber}
                  onChange={(e) => setItrNumber(e.target.value)}
                  className={`${fieldCls} font-mono tabular-nums`}
                />
              </div>

              <div>
                <label htmlFor="itr-brand-input" className={labelCls}>
                  Brand
                </label>
                <input
                  id="itr-brand-input"
                  type="text"
                  value={brand}
                  onChange={(e) => setBrand(e.target.value)}
                  className={fieldCls}
                />
              </div>
            </div>

            <div className="grid grid-cols-1 sm:grid-cols-3 gap-4">
              <div className="sm:col-span-2">
                <label htmlFor="itr-store-input" className={labelCls}>
                  Store Name (Master Warehouse)
                </label>
                <input
                  id="itr-store-input"
                  type="text"
                  list="create-itr-stores"
                  value={storeName}
                  onChange={(e) => handleStoreChange(e.target.value)}
                  placeholder="Pilih atau ketik Store Name..."
                  className={fieldCls}
                />
                <datalist id="create-itr-stores">
                  {stores.map((s) => (
                    <option key={s.id} value={s.warehouseName}>
                      {s.warehouseCode} - {s.warehouseName}
                    </option>
                  ))}
                </datalist>
              </div>
              <div>
                <label htmlFor="itr-towh-input" className={labelCls}>
                  To WH
                </label>
                <input
                  id="itr-towh-input"
                  type="text"
                  value={toWarehouse}
                  onChange={(e) => setToWarehouse(e.target.value)}
                  placeholder="BPKDSCGI"
                  className={`${fieldCls} font-mono`}
                />
              </div>
            </div>

            <div className="grid grid-cols-1 sm:grid-cols-3 gap-4">
              <div>
                <label htmlFor="itr-filter-input" className={labelCls}>
                  Filter
                </label>
                <input
                  id="itr-filter-input"
                  type="text"
                  value={filter}
                  onChange={(e) => setFilter(e.target.value)}
                  className={fieldCls}
                />
              </div>
              <div>
                <label htmlFor="itr-prepare-input" className={labelCls}>
                  Prepare
                </label>
                <input
                  id="itr-prepare-input"
                  type="text"
                  value={prepare}
                  onChange={(e) => setPrepare(e.target.value)}
                  className={fieldCls}
                />
              </div>
              <div>
                <label htmlFor="itr-qty-input" className={labelCls}>
                  ITR Qty
                </label>
                <input
                  id="itr-qty-input"
                  type="number"
                  min={0}
                  value={itrQty}
                  onChange={(e) => setItrQty(e.target.value)}
                  className={`${fieldCls} font-mono tabular-nums`}
                />
              </div>
            </div>

            <div className="grid grid-cols-1 sm:grid-cols-3 gap-4">
              <div>
                <label htmlFor="itr-from-input" className={labelCls}>
                  From WH
                </label>
                <input
                  id="itr-from-input"
                  type="text"
                  value={fromWarehouse}
                  onChange={(e) => setFromWarehouse(e.target.value)}
                  className={`${fieldCls} font-mono`}
                />
              </div>
              <div>
                <label htmlFor="itr-reason-input" className={labelCls}>
                  Reason
                </label>
                <select
                  id="itr-reason-input"
                  value={reason}
                  onChange={(e) => setReason(e.target.value)}
                  className={fieldCls}
                >
                  <option value="Replenishment">Replenishment</option>
                  <option value="Stock Consolidation">Stock Consolidation</option>
                  <option value="EOS Pull Out">EOS Pull Out</option>
                  <option value="Inter-Store Transfer">Inter-Store Transfer</option>
                  <option value="New Arrival">New Arrival</option>
                  <option value="Promo Allocation">Promo Allocation</option>
                  <option value="Return">Return</option>
                </select>
              </div>
              <div>
                <label htmlFor="itr-status-input" className={labelCls}>
                  Status Awal
                </label>
                <select
                  id="itr-status-input"
                  value={status}
                  onChange={(e) => setStatus(e.target.value as TransferStatus)}
                  className={fieldCls}
                >
                  <option value="Open">Open</option>
                  <option value="TIn">TIn</option>
                  <option value="Closed">Closed</option>
                  <option value="Cancel Y">Cancel Y</option>
                </select>
              </div>
            </div>

            <div className="grid grid-cols-1 sm:grid-cols-2 gap-4">
              <div>
                <label htmlFor="itr-due-input" className={labelCls}>
                  Due Date
                </label>
                <input
                  id="itr-due-input"
                  type="date"
                  value={dueDate}
                  onChange={(e) => setDueDate(e.target.value)}
                  className={`${fieldCls} font-mono tabular-nums`}
                />
              </div>
              <div>
                <label htmlFor="itr-remarks-input" className={labelCls}>
                  ITR Remarks
                </label>
                <input
                  id="itr-remarks-input"
                  type="text"
                  value={remarks}
                  onChange={(e) => setRemarks(e.target.value)}
                  placeholder="Catatan tambahan..."
                  className={fieldCls}
                />
              </div>
            </div>
          </div>

          <div className="px-6 py-3.5 bg-[var(--surface-panel)] border-t border-neutral-200/80 flex items-center justify-end gap-2">
            <button
              type="button"
              onClick={onClose}
              className="saas-btn-secondary h-8 px-3.5 rounded-md text-[12.5px] font-medium"
            >
              Batal
            </button>
            <button
              type="submit"
              disabled={submitting}
              className="saas-btn-primary h-8 px-4 rounded-md text-[12.5px] font-medium disabled:opacity-50"
            >
              {submitting ? 'Menyimpan...' : `Simpan ${targetLabel}`}
            </button>
          </div>
        </form>
      </div>
    </div>
  );
}
