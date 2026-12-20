import React, { useEffect, useState } from 'react';
import {
  Check,
  Cloud,
  CloudUpload,
  Copy,
  LogIn,
  LogOut,
  RefreshCw,
  Users,
  X,
} from 'lucide-react';
import type { User } from 'firebase/auth';
import {
  buildWorkspaceShareUrl,
  isValidWorkspaceCode,
  normalizeWorkspaceCode,
  type WorkspaceRole,
} from '../lib/firestoreStore';

export interface LocalDataSummary {
  itrCount: number;
  itrGpsCount: number;
  reportCount: number;
  reportGpsCount: number;
  soCount: number;
  soGpsCount: number;
  soWholesaleYunaCount: number;
  soWholesaleGpsCount: number;
  intercompanyCount: number;
  itrListCount: number;
  storeCount: number;
  totalCount: number;
}

interface CloudSyncModalProps {
  open: boolean;
  onClose: () => void;
  user: User | null;
  signingIn: boolean;
  authError: string | null;
  onSignIn: () => Promise<void>;
  onSignOut: () => Promise<void>;
  onClearAuthError: () => void;
  workspaceCode: string | null;
  invitedWorkspaceCode: string | null;
  workspaceRole: WorkspaceRole | null;
  connected: boolean;
  activeClients: number;
  switchingWorkspace: boolean;
  uploadingToCloud: boolean;
  localSummary: LocalDataSummary;
  onSwitchWorkspace: (code: string) => Promise<void>;
  onUploadLocalToCloud: () => Promise<number>;
}

export const CloudSyncModal: React.FC<CloudSyncModalProps> = ({
  open,
  onClose,
  user,
  signingIn,
  authError,
  onSignIn,
  onSignOut,
  onClearAuthError,
  workspaceCode,
  invitedWorkspaceCode,
  workspaceRole,
  connected,
  activeClients,
  switchingWorkspace,
  uploadingToCloud,
  localSummary,
  onSwitchWorkspace,
  onUploadLocalToCloud,
}) => {
  const [codeInput, setCodeInput] = useState(workspaceCode ?? invitedWorkspaceCode ?? '');
  const [codeError, setCodeError] = useState<string | null>(null);
  const [copied, setCopied] = useState(false);
  const [uploadStatus, setUploadStatus] = useState<string | null>(null);

  useEffect(() => {
    if (open) {
      setCodeInput(workspaceCode ?? invitedWorkspaceCode ?? '');
      setCodeError(null);
      setCopied(false);
      setUploadStatus(null);
    }
  }, [open, workspaceCode, invitedWorkspaceCode]);

  useEffect(() => {
    if (!open) return;
    const onKeyDown = (e: KeyboardEvent) => {
      if (e.key === 'Escape') onClose();
    };
    window.addEventListener('keydown', onKeyDown);
    return () => window.removeEventListener('keydown', onKeyDown);
  }, [open, onClose]);

  if (!open) return null;

  const shareUrl = workspaceCode ? buildWorkspaceShareUrl(workspaceCode) : '';

  const handleCopyShareLink = async () => {
    if (!shareUrl) return;
    try {
      if (navigator.clipboard && navigator.clipboard.writeText) {
        await navigator.clipboard.writeText(shareUrl);
      } else {
        const ta = document.createElement('textarea');
        ta.value = shareUrl;
        ta.style.position = 'fixed';
        ta.style.opacity = '0';
        document.body.appendChild(ta);
        ta.select();
        document.execCommand('copy');
        document.body.removeChild(ta);
      }
      setCopied(true);
      setTimeout(() => setCopied(false), 2400);
    } catch {
      setCodeError('Gagal menyalin link otomatis. Pilih dan salin URL di kotak secara manual.');
    }
  };

  const handleApplyWorkspaceCode = async (e: React.FormEvent) => {
    e.preventDefault();
    const cleaned = normalizeWorkspaceCode(codeInput);
    setCodeInput(cleaned);
    if (!isValidWorkspaceCode(cleaned)) {
      setCodeError('Kode ruang kerja harus 4–24 karakter (huruf kapital A-Z, angka 0-9, atau tanda hubung -).');
      return;
    }
    setCodeError(null);
    setUploadStatus(null);
    try {
      await onSwitchWorkspace(cleaned);
    } catch (err) {
      setCodeError(err instanceof Error ? err.message : 'Gagal berpindah ruang kerja.');
    }
  };

  const handleUploadClick = async () => {
    setCodeError(null);
    setUploadStatus(null);
    try {
      const count = await onUploadLocalToCloud();
      setUploadStatus(
        `Berhasil menyinkronkan ${count} baris data lokal ke ruang kerja ${workspaceCode}.`
      );
    } catch (err) {
      setCodeError(err instanceof Error ? err.message : 'Gagal mengupload data lokal ke Cloud.');
    }
  };

  const roleStatusText = switchingWorkspace
    ? 'Menyambungkan...'
    : connected
      ? workspaceRole === 'owner'
        ? 'Tersambung (Pemilik)'
        : 'Tersambung (Anggota Tim)'
      : 'Menghubungkan...';

  return (
    <div
      className="fixed inset-0 z-50 flex items-center justify-center bg-neutral-950/35 backdrop-blur-[2px] p-4"
      onClick={onClose}
      role="dialog"
      aria-modal="true"
      aria-labelledby="cloud-sync-modal-title"
    >
      <div
        className="bg-white rounded-xl border border-neutral-200/90 shadow-2xl w-full max-w-[540px] overflow-hidden"
        onClick={(e) => e.stopPropagation()}
      >
        {/* Header */}
        <div className="px-6 py-4 border-b border-neutral-200/75 flex items-start justify-between gap-4">
          <div className="flex items-start gap-3 min-w-0">
            <div className="w-8 h-8 rounded-lg bg-neutral-100 border border-neutral-200/80 text-neutral-700 inline-flex items-center justify-center shrink-0 mt-0.5">
              <Cloud className="w-4 h-4" />
            </div>
            <div className="min-w-0">
              <h2
                id="cloud-sync-modal-title"
                className="text-[15px] font-semibold text-neutral-900 tracking-tight truncate"
              >
                Cloud Sync &amp; Share Live
              </h2>
              <p className="text-[12px] text-neutral-500 mt-0.5 leading-relaxed">
                Sinkronisasi real-time antar perangkat dalam ruang kerja yang sama.
              </p>
            </div>
          </div>
          <button
            type="button"
            onClick={onClose}
            aria-label="Tutup dialog sinkronisasi"
            className="w-7 h-7 inline-flex items-center justify-center rounded-md text-neutral-400 hover:text-neutral-900 hover:bg-neutral-100 transition-colors shrink-0"
          >
            <X className="w-4 h-4" />
          </button>
        </div>

        <div className="p-6 space-y-4 max-h-[75vh] overflow-y-auto">
          {authError && (
            <div
              role="alert"
              className="rounded-lg border border-rose-200 bg-rose-50 px-3.5 py-2.5 text-[12px] text-rose-700 flex items-start justify-between gap-2"
            >
              <span className="leading-relaxed">{authError}</span>
              <button
                type="button"
                onClick={onClearAuthError}
                className="text-rose-700 hover:underline font-medium shrink-0"
              >
                Tutup
              </button>
            </div>
          )}

          {/* 1. Account Card */}
          <div className="rounded-lg border border-neutral-200/80 bg-[var(--surface-sidebar)] px-4 py-3.5 flex items-center justify-between gap-3">
            {user ? (
              <>
                <div className="min-w-0">
                  <div className="text-[13px] font-semibold text-neutral-900 truncate">
                    {user.displayName || 'Akun Google'}
                  </div>
                  <div className="text-[12px] text-neutral-500 truncate">{user.email}</div>
                </div>
                <button
                  type="button"
                  onClick={() => void onSignOut()}
                  className="saas-btn-secondary h-8 inline-flex items-center gap-1.5 px-3 rounded-md text-[12px] font-medium shrink-0"
                >
                  <LogOut className="w-3.5 h-3.5" />
                  <span>Keluar</span>
                </button>
              </>
            ) : (
              <div className="w-full space-y-3">
                <div>
                  <div className="text-[13px] font-semibold text-neutral-900">
                    Masuk Google untuk Share Live
                  </div>
                  <p className="text-[12px] text-neutral-500 mt-1 leading-relaxed">
                    {invitedWorkspaceCode ? (
                      <>
                        Anda membuka link ruang kerja{' '}
                        <span className="font-mono font-semibold text-neutral-900">
                          {invitedWorkspaceCode}
                        </span>
                        . Masuk dengan akun Google apa saja untuk langsung berkolaborasi secara real-time.
                      </>
                    ) : (
                      'Gunakan akun Google apa saja untuk membuat ruang kerja bersama dan membagikan link live ke tim Anda.'
                    )}
                  </p>
                </div>
                <button
                  type="button"
                  onClick={() => void onSignIn()}
                  disabled={signingIn}
                  className="saas-btn-primary w-full h-8 inline-flex items-center justify-center gap-2 px-4 rounded-md text-[12.5px] font-medium disabled:opacity-60"
                >
                  <LogIn className="w-3.5 h-3.5" />
                  <span>
                    {signingIn
                      ? 'Membuka Login Google...'
                      : invitedWorkspaceCode
                        ? `Masuk Google & Gabung ${invitedWorkspaceCode}`
                        : 'Masuk dengan Google'}
                  </span>
                </button>
              </div>
            )}
          </div>

          {user && workspaceCode && (
            <>
              {/* 2. Active Shared Workspace Card */}
              <div className="rounded-lg border border-neutral-200/80 bg-white px-4 py-3.5 space-y-2.5">
                <div className="flex items-center justify-between gap-2">
                  <div className="flex items-center gap-2 text-[12.5px] font-semibold text-neutral-800">
                    <Users className="w-4 h-4 text-neutral-500 shrink-0" />
                    <span>Ruang Kerja Aktif</span>
                  </div>
                  <span
                    className={`text-[12px] font-medium ${
                      connected && !switchingWorkspace ? 'text-emerald-600' : 'text-amber-600'
                    }`}
                  >
                    {roleStatusText}
                    {connected && !switchingWorkspace && activeClients > 1
                      ? ` · ${activeClients} online`
                      : ''}
                  </span>
                </div>

                <div className="flex items-center gap-2">
                  <input
                    type="text"
                    readOnly
                    value={shareUrl}
                    onFocus={(e) => e.currentTarget.select()}
                    aria-label="Link berbagi ruang kerja tim"
                    className="saas-input flex-1 min-w-0 h-8 px-2.5 rounded-md text-[12px] font-mono text-neutral-700"
                  />
                  <button
                    type="button"
                    onClick={() => void handleCopyShareLink()}
                    className={`h-8 inline-flex items-center gap-1.5 px-3 rounded-md text-[12px] font-medium shrink-0 transition-colors ${
                      copied
                        ? 'bg-emerald-600 text-white'
                        : 'saas-btn-primary'
                    }`}
                  >
                    {copied ? <Check className="w-3.5 h-3.5" /> : <Copy className="w-3.5 h-3.5" />}
                    <span>{copied ? 'Tersalin!' : 'Salin Link Tim'}</span>
                  </button>
                </div>

                <p className="text-[11.5px] text-neutral-500 leading-relaxed">
                  Siapa pun dengan akun Google yang membuka link ini langsung tersinkron real-time di ruang kerja{' '}
                  <span className="font-mono font-semibold text-neutral-800">{workspaceCode}</span>.
                  {' '}Jika baru memperbarui aplikasi, klik <strong className="font-medium text-neutral-700">Share</strong> di kanan atas AI Studio agar link publik memakai versi terbaru.
                </p>
              </div>

              {/* 3. Create / Join Other Workspace Code Card */}
              <form
                onSubmit={(e) => void handleApplyWorkspaceCode(e)}
                className="rounded-lg border border-neutral-200/80 bg-white px-4 py-3.5 space-y-2.5"
              >
                <label
                  htmlFor="workspace-code-input"
                  className="block text-[12.5px] font-semibold text-neutral-800"
                >
                  Buat / Gabung Kode Ruang Kerja Lain
                </label>

                <div className="flex items-center gap-2">
                  <input
                    id="workspace-code-input"
                    type="text"
                    value={codeInput}
                    onChange={(e) => {
                      setCodeInput(e.target.value.toUpperCase());
                      if (codeError) setCodeError(null);
                    }}
                    placeholder="Contoh: ITR-TIM01"
                    maxLength={24}
                    className="saas-input flex-1 min-w-0 h-8 px-2.5 rounded-md text-[12px] font-mono font-medium placeholder:text-neutral-400"
                  />
                  <button
                    type="submit"
                    disabled={switchingWorkspace}
                    className="saas-btn-secondary h-8 inline-flex items-center gap-1.5 px-3 rounded-md text-[12px] font-medium shrink-0 disabled:opacity-60"
                  >
                    <RefreshCw className={`w-3.5 h-3.5 ${switchingWorkspace ? 'animate-spin' : ''}`} />
                    <span>{switchingWorkspace ? 'Memuat...' : 'Gunakan'}</span>
                  </button>
                </div>

                <p className="text-[11.5px] text-neutral-400">
                  Gunakan huruf kapital, angka, atau tanda hubung (4–24 karakter).
                </p>
              </form>

              {/* 4. Sync Local Data to Cloud Card */}
              <div className="rounded-lg border border-neutral-200/80 bg-[var(--surface-sidebar)] px-4 py-3.5 flex items-center justify-between gap-3">
                <div className="min-w-0">
                  <div className="text-[12.5px] font-semibold text-neutral-800">
                    Sinkronkan data lokal ke cloud?
                  </div>
                  <div className="text-[11.5px] text-neutral-500 mt-0.5 tabular-nums">
                    {localSummary.totalCount} baris ({localSummary.itrCount} ITR · {localSummary.itrGpsCount} ITR GPS · {localSummary.reportCount} Report · {localSummary.reportGpsCount} Report GPS · {localSummary.soCount} SO · {localSummary.soGpsCount} SO GPS · {localSummary.soWholesaleYunaCount} SO WS YUNA · {localSummary.soWholesaleGpsCount} SO WS GPS · {localSummary.intercompanyCount} IC · {localSummary.itrListCount} List · {localSummary.storeCount} Store)
                  </div>
                </div>
                <button
                  type="button"
                  onClick={() => void handleUploadClick()}
                  disabled={uploadingToCloud || switchingWorkspace}
                  className="saas-btn-secondary h-8 inline-flex items-center gap-1.5 px-3 rounded-md text-[12px] font-medium shrink-0 disabled:opacity-60"
                >
                  <CloudUpload className="w-3.5 h-3.5 text-neutral-600" />
                  <span>{uploadingToCloud ? 'Mengupload...' : 'Upload ke Cloud'}</span>
                </button>
              </div>
            </>
          )}

          {codeError && (
            <div className="rounded-lg border border-rose-200 bg-rose-50 px-3.5 py-2.5 text-[12px] text-rose-700">
              {codeError}
            </div>
          )}

          {uploadStatus && (
            <div className="rounded-lg border border-emerald-200 bg-emerald-50 px-3.5 py-2.5 text-[12px] text-emerald-700 font-medium">
              {uploadStatus}
            </div>
          )}
        </div>

        <div className="px-6 py-3.5 bg-[var(--surface-panel)] border-t border-neutral-200/80 flex items-center justify-end">
          <button
            type="button"
            onClick={onClose}
            className="saas-btn-secondary h-8 px-3.5 rounded-md text-[12.5px] font-medium"
          >
            Tutup
          </button>
        </div>
      </div>
    </div>
  );
};
