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
  BOOTSTRAPPED_ADMIN_EMAIL,
  db,
  googleProvider,
  handleFirestoreError,
  OperationType,
} from '../firebase';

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
  authError: string | null;
  signingIn: boolean;
  signInWithGoogle: () => Promise<void>;
  signOutUser: () => Promise<void>;
  recheckAccess: () => Promise<void>;
}

const AuthContext = createContext<AuthContextValue | null>(null);

export function AuthProvider({ children }: { children: ReactNode }) {
  const [authReady, setAuthReady] = useState(false);
  const [user, setUser] = useState<User | null>(null);
  const [accessState, setAccessState] = useState<AccessState>('loading');
  const [isAdmin, setIsAdmin] = useState(false);
  const [authError, setAuthError] = useState<string | null>(null);
  const [signingIn, setSigningIn] = useState(false);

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

    if (emailLower === BOOTSTRAPPED_ADMIN_EMAIL) {
      setIsAdmin(true);
      setAccessState('authorized');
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
    } catch (error) {
      const message = error instanceof Error ? error.message : String(error);
      if (message.toLowerCase().includes('permission') || message.toLowerCase().includes('insufficient')) {
        handleFirestoreError(error, OperationType.GET, memberPath);
      }
      setAuthError('Không thể kiểm tra quyền thành viên trên Firebase. Vui lòng thử lại.');
      setIsAdmin(false);
      setAccessState('unauthorized');
    }
  }, []);

  useEffect(() => {
    const unsubscribe = onAuthStateChanged(auth, (nextUser) => {
      setUser(nextUser);
      setAuthReady(true);
      setAuthError(null);
      void verifyUserMembership(nextUser);
    });
    return unsubscribe;
  }, [verifyUserMembership]);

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
    await signOut(auth);
  }, []);

  const recheckAccess = useCallback(async () => {
    setAuthError(null);
    await verifyUserMembership(auth.currentUser);
  }, [verifyUserMembership]);

  return (
    <AuthContext.Provider
      value={{
        authReady,
        user,
        accessState,
        isAdmin,
        authError,
        signingIn,
        signInWithGoogle,
        signOutUser,
        recheckAccess,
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
