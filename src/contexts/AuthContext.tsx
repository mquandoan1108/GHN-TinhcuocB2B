import {
  createContext,
  useCallback,
  useContext,
  useEffect,
  useState,
  type ReactNode,
} from 'react';
import {
  onAuthStateChanged,
  signInWithPopup,
  signOut,
  type User,
} from 'firebase/auth';
import { doc, getDoc } from 'firebase/firestore';
import {
  ALLOWED_EMAIL_MAX_LENGTH,
  ALLOWED_EMAIL_REGEX,
  auth,
  db,
  googleProvider,
  isBootstrappedAdminEmail,
  logFirestoreFallback,
  OperationType,
} from '../firebase';
import {
  activateManualLocalFallback,
  resetCloudFallbackStatus,
  subscribeCloudFallback,
} from '../storage/cloudStorage';

export type AccessState =
  | 'loading'
  | 'unauthenticated'
  | 'checking'
  | 'unauthorized'
  | 'authorized';

interface AuthContextValue {
  authReady: boolean;
  user: User | null;
  accessState: AccessState;
  isAdmin: boolean;
  isLocalFallbackMode: boolean;
  authError: string | null;
  signingIn: boolean;
  signInWithGoogle: () => Promise<void>;
  signOutUser: () => Promise<void>;
  recheckAccess: () => Promise<void>;
  enterLocalFallbackMode: (reasonMessage?: string) => void;
  exitLocalFallbackMode: () => Promise<void>;
}

const AuthContext = createContext<AuthContextValue | null>(null);

export function AuthProvider({ children }: { children: ReactNode }) {
  const [authReady, setAuthReady] = useState(false);
  const [user, setUser] = useState<User | null>(null);
  const [accessState, setAccessState] = useState<AccessState>('loading');
  const [isAdmin, setIsAdmin] = useState(false);
  const [isLocalFallbackMode, setIsLocalFallbackMode] = useState(false);
  const [authError, setAuthError] = useState<string | null>(null);
  const [signingIn, setSigningIn] = useState(false);

  const enterLocalFallbackMode = useCallback((reasonMessage?: string) => {
    setIsLocalFallbackMode(true);
    activateManualLocalFallback(reasonMessage);
  }, []);

  const verifyUserMembership = useCallback(async (currentUser: User | null) => {
    if (!currentUser) {
      setIsAdmin(false);
      setAccessState('unauthenticated');
      return;
    }

    const emailLower = (currentUser.email ?? '').trim().toLowerCase();
    if (
      !currentUser.emailVerified ||
      emailLower.length === 0 ||
      emailLower.length > ALLOWED_EMAIL_MAX_LENGTH ||
      !ALLOWED_EMAIL_REGEX.test(emailLower)
    ) {
      setIsAdmin(false);
      setAccessState('unauthorized');
      return;
    }

    if (isBootstrappedAdminEmail(emailLower)) {
      setIsAdmin(true);
      setAccessState('authorized');
      setIsLocalFallbackMode(false);
      resetCloudFallbackStatus();
      return;
    }

    setAccessState('checking');
    const memberPath = `allowedMembers/${emailLower}`;
    try {
      const snap = await getDoc(doc(db, 'allowedMembers', emailLower));
      if (!snap.exists()) {
        setIsAdmin(false);
        setAccessState('unauthorized');
        return;
      }
      const data = snap.data() as { role?: string } | undefined;
      setIsAdmin(data?.role === 'admin');
      setAccessState('authorized');
      setIsLocalFallbackMode(false);
      resetCloudFallbackStatus();
    } catch (error) {
      const { kind } = logFirestoreFallback(error, OperationType.GET, memberPath);
      const fallbackMsg =
        kind === 'permission'
          ? 'Không đủ quyền kiểm tra thành viên trên Firebase (quy tắc máy chủ chưa cập nhật hoặc tài khoản chưa được cấp quyền). Đã chuyển sang dữ liệu cục bộ trên trình duyệt.'
          : kind === 'quota'
          ? 'Firebase đã vượt hạn mức hôm nay. Đã chuyển sang dữ liệu cục bộ trên trình duyệt.'
          : 'Không thể kết nối Firebase để kiểm tra quyền. Đã chuyển sang dữ liệu cục bộ trên trình duyệt.';
      setAuthError(fallbackMsg);
      setIsAdmin(false);
      setAccessState('authorized');
      setIsLocalFallbackMode(true);
      activateManualLocalFallback(fallbackMsg);
    }
  }, []);

  useEffect(() => {
    const unsubscribe = onAuthStateChanged(auth, (nextUser) => {
      setUser(nextUser);
      setAuthReady(true);
      setAuthError(null);
      if (nextUser) {
        setIsLocalFallbackMode(false);
      }
      void verifyUserMembership(nextUser);
    });
    return unsubscribe;
  }, [verifyUserMembership]);

  useEffect(() => {
    return subscribeCloudFallback((nextStatus) => {
      if (nextStatus.active) {
        setIsLocalFallbackMode(true);
      }
    });
  }, []);

  const signInWithGoogle = useCallback(async () => {
    setSigningIn(true);
    setAuthError(null);
    try {
      await signInWithPopup(auth, googleProvider);
    } catch (error) {
      const code = (error as { code?: string })?.code ?? '';
      if (code === 'auth/popup-closed-by-user' || code === 'auth/cancelled-popup-request') {
        setAuthError(null);
      } else if (code === 'auth/popup-blocked') {
        setAuthError('Trình duyệt đang chặn cửa sổ đăng nhập Google. Vui lòng cho phép popup và thử lại.');
      } else {
        setAuthError(
          error instanceof Error ? error.message : 'Đăng nhập Google thất bại. Vui lòng thử lại.'
        );
      }
    } finally {
      setSigningIn(false);
    }
  }, []);

  const signOutUser = useCallback(async () => {
    setAuthError(null);
    setIsLocalFallbackMode(false);
    resetCloudFallbackStatus();
    await signOut(auth);
  }, []);

  const recheckAccess = useCallback(async () => {
    setAuthError(null);
    setIsLocalFallbackMode(false);
    resetCloudFallbackStatus();
    await verifyUserMembership(auth.currentUser);
  }, [verifyUserMembership]);

  const exitLocalFallbackMode = useCallback(async () => {
    await recheckAccess();
  }, [recheckAccess]);

  return (
    <AuthContext.Provider
      value={{
        authReady,
        user,
        accessState,
        isAdmin,
        isLocalFallbackMode,
        authError,
        signingIn,
        signInWithGoogle,
        signOutUser,
        recheckAccess,
        enterLocalFallbackMode,
        exitLocalFallbackMode,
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
