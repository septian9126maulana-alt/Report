import React, { createContext, useCallback, useContext, useEffect, useState } from 'react';
import { onAuthStateChanged, signInWithPopup, signOut, type User } from 'firebase/auth';
import { auth, googleAuthProvider } from '../lib/firebase';

interface AuthContextValue {
  user: User | null;
  authReady: boolean;
  signingIn: boolean;
  authError: string | null;
  signInWithGoogle: () => Promise<void>;
  signOutUser: () => Promise<void>;
  clearAuthError: () => void;
}

const AuthContext = createContext<AuthContextValue | undefined>(undefined);

export function AuthProvider({ children }: { children: React.ReactNode }) {
  const [user, setUser] = useState<User | null>(null);
  const [authReady, setAuthReady] = useState(false);
  const [signingIn, setSigningIn] = useState(false);
  const [authError, setAuthError] = useState<string | null>(null);

  useEffect(() => {
    const unsubscribe = onAuthStateChanged(auth, (nextUser) => {
      setUser(nextUser);
      setAuthReady(true);
    });
    return () => unsubscribe();
  }, []);

  const signInWithGoogle = useCallback(async () => {
    setSigningIn(true);
    setAuthError(null);
    try {
      await signInWithPopup(auth, googleAuthProvider);
    } catch (err) {
      const code = (err as { code?: string })?.code ?? '';
      console.error('Google sign-in error:', code, err);
      if (code === 'auth/popup-closed-by-user' || code === 'auth/cancelled-popup-request') {
        setAuthError(null);
      } else if (code === 'auth/popup-blocked') {
        setAuthError(
          'Pop-up login Google diblokir browser. Izinkan pop-up pada address bar lalu klik "Aktifkan Cloud Real-Time" lagi.'
        );
      } else if (code === 'auth/unauthorized-domain') {
        const host = typeof window !== 'undefined' ? window.location.hostname : 'domain ini';
        setAuthError(
          `Domain (${host}) belum diotorisasi di Firebase Auth. Buka aplikasi melalui URL pratinjau/publikasi resmi atau tambahkan domain ini ke Authorized Domains di Firebase Console.`
        );
      } else if (code === 'auth/web-storage-unsupported') {
        setAuthError(
          'Browser memblokir cookie/penyimpanan pihak ketiga di dalam iframe. Buka aplikasi di tab baru (ikon "Open in new tab") lalu coba login Google kembali.'
        );
      } else if (code === 'auth/operation-not-allowed') {
        setAuthError(
          'Metode login Google belum aktif pada proyek Firebase. Aktifkan Google Sign-In di Firebase Console > Authentication.'
        );
      } else if (code === 'auth/network-request-failed') {
        setAuthError(
          'Koneksi jaringan terputus saat menghubungi layanan autentikasi Google. Periksa koneksi internet lalu coba lagi.'
        );
      } else if (code === 'auth/internal-error') {
        setAuthError(
          'Gagal membuka sesi login Google di jendela pratinjau. Coba buka aplikasi di tab baru atau izinkan pop-up & cookie pihak ketiga lalu ulangi.'
        );
      } else {
        const detail = code ? ` (${code})` : '';
        setAuthError(
          `${err instanceof Error ? err.message : 'Gagal masuk dengan akun Google.'}${detail}`
        );
      }
    } finally {
      setSigningIn(false);
    }
  }, []);

  const signOutUser = useCallback(async () => {
    setAuthError(null);
    try {
      await signOut(auth);
    } catch (err) {
      setAuthError(err instanceof Error ? err.message : 'Gagal keluar dari akun.');
    }
  }, []);

  const clearAuthError = useCallback(() => setAuthError(null), []);

  return (
    <AuthContext.Provider
      value={{
        user,
        authReady,
        signingIn,
        authError,
        signInWithGoogle,
        signOutUser,
        clearAuthError,
      }}
    >
      {children}
    </AuthContext.Provider>
  );
}

export function useAuth(): AuthContextValue {
  const ctx = useContext(AuthContext);
  if (!ctx) {
    throw new Error('useAuth must be used inside AuthProvider');
  }
  return ctx;
}
