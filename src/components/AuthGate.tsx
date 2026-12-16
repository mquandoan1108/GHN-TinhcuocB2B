import type { ReactNode } from 'react';
import { HardDrive, Loader2, LogOut, RefreshCw, ShieldAlert } from 'lucide-react';
import { useAuth } from '../contexts/AuthContext';
import { BOOTSTRAPPED_ADMIN_EMAILS } from '../firebase';

export function AuthGate({ children }: { children: ReactNode }) {
  const {
    authReady,
    user,
    accessState,
    isLocalFallbackMode,
    authError,
    signingIn,
    signInWithGoogle,
    signOutUser,
    recheckAccess,
    enterLocalFallbackMode,
  } = useAuth();

  if (isLocalFallbackMode) {
    return <>{children}</>;
  }

  if (!authReady || accessState === 'loading' || accessState === 'checking') {
    return (
      <div className="min-h-screen bg-[#F7F9FB] flex items-center justify-center p-4">
        <div className="w-full max-w-sm rounded-2xl border border-[#E5ECF2] bg-white p-7 text-center shadow-xs">
          <div className="mx-auto flex h-12 w-12 items-center justify-center rounded-2xl bg-[#EDF4F8] text-[#004A70]">
            <Loader2 className="h-6 w-6 animate-spin" />
          </div>
          <h1 className="mt-4 font-display text-base font-bold text-[#004A70]">
            Đối soát bảng kê
          </h1>
          <p className="mt-1.5 text-sm text-[#64748B]">
            {accessState === 'checking'
              ? 'Đang kiểm tra quyền thành viên nhóm...'
              : 'Đang kết nối phiên đăng nhập...'}
          </p>
        </div>
      </div>
    );
  }

  if (accessState === 'unauthenticated') {
    return (
      <div className="min-h-screen bg-[#F7F9FB] flex items-center justify-center p-4">
        <div className="w-full max-w-md rounded-2xl border border-[#E5ECF2] bg-white p-7 shadow-xs">
          <div className="flex items-center gap-3">
            <span className="flex h-10 w-10 shrink-0 items-center justify-center rounded-xl bg-[#F26522] text-white shadow-xs">
              <svg viewBox="0 0 24 24" className="h-5 w-5" fill="none" aria-hidden="true">
                <path
                  d="M4 7.5L12 3.5L20 7.5V16.5L12 20.5L4 16.5V7.5Z"
                  stroke="currentColor"
                  strokeWidth="2"
                  strokeLinejoin="round"
                />
                <path
                  d="M12 12L20 7.5M12 12V20.5M12 12L4 7.5"
                  stroke="#FFFFFF"
                  strokeWidth="2"
                  strokeLinecap="round"
                />
              </svg>
            </span>
            <div>
              <h1 className="font-display text-lg font-bold text-[#004A70]">
                Đối soát bảng kê
              </h1>
              <p className="text-xs font-medium text-[#64748B]">
                Kho hồ sơ khách hàng dùng chung qua Firebase
              </p>
            </div>
          </div>

          <p className="mt-5 text-sm leading-relaxed text-[#475569]">
            Đăng nhập bằng tài khoản Google để truy cập và đồng bộ toàn bộ hồ sơ công thức khách hàng, file mẫu Excel và nhật ký sai sót của nhóm.
          </p>

          {authError && (
            <div className="mt-4 rounded-xl border border-red-200 bg-red-50 px-3.5 py-2.5 text-xs text-red-800">
              {authError}
            </div>
          )}

          <button
            type="button"
            onClick={() => void signInWithGoogle()}
            disabled={signingIn}
            className="mt-6 flex w-full min-h-[44px] items-center justify-center gap-2.5 rounded-xl bg-[#004A70] px-4 py-2.5 text-sm font-semibold text-white hover:bg-[#003856] disabled:opacity-60 transition-colors"
          >
            {signingIn ? (
              <Loader2 className="h-4 w-4 animate-spin" />
            ) : (
              <span className="flex h-5 w-5 items-center justify-center rounded-full bg-white text-xs font-bold text-[#004A70]">
                G
              </span>
            )}
            <span>{signingIn ? 'Đang mở cửa sổ Google...' : 'Đăng nhập bằng Google'}</span>
          </button>

          <button
            type="button"
            onClick={() => enterLocalFallbackMode()}
            className="mt-2.5 flex w-full min-h-[40px] items-center justify-center gap-2 rounded-xl border border-[#D2DDE6] bg-white px-4 py-2 text-xs font-semibold text-[#004A70] hover:bg-[#EDF4F8] transition-colors"
          >
            <HardDrive className="h-3.5 w-3.5 text-[#F26522]" />
            <span>Dùng dữ liệu cục bộ trên trình duyệt</span>
          </button>

          <p className="mt-4 text-center text-xs text-[#64748B]">
            Chỉ thành viên được cấp quyền trong danh sách nhóm mới có thể đồng bộ kho Firebase chung.
          </p>
        </div>
      </div>
    );
  }

  if (accessState === 'unauthorized') {
    return (
      <div className="min-h-screen bg-[#F7F9FB] flex items-center justify-center p-4">
        <div className="w-full max-w-md rounded-2xl border border-[#E5ECF2] bg-white p-7 shadow-xs">
          <div className="flex items-start gap-3">
            <span className="flex h-10 w-10 shrink-0 items-center justify-center rounded-xl bg-[#FFF4ED] text-[#F26522]">
              <ShieldAlert className="h-5 w-5" />
            </span>
            <div className="min-w-0 flex-1">
              <h1 className="font-display text-lg font-bold text-[#004A70]">
                Tài khoản chưa được cấp quyền
              </h1>
              <p className="mt-1 text-sm text-[#475569]">
                Email hiện tại chưa nằm trong danh sách thành viên của kho dữ liệu nhóm.
              </p>
            </div>
          </div>

          <div className="mt-4 rounded-xl border border-[#E5ECF2] bg-[#F7F9FB] p-3.5 text-xs">
            <div className="text-[#64748B]">Email đang đăng nhập</div>
            <div className="mt-1 font-mono text-sm font-semibold text-[#004A70] break-all">
              {user?.email ?? 'Không xác định'}
            </div>
          </div>

          <p className="mt-3 text-xs leading-relaxed text-[#64748B]">
            Vui lòng gửi email trên cho quản trị viên (
            <span className="font-mono text-[#004A70]">{BOOTSTRAPPED_ADMIN_EMAILS.join(' / ')}</span>
            ) để được thêm vào danh sách thành viên. Sau khi được cấp quyền, nhấn Kiểm tra lại.
          </p>

          {authError && (
            <div className="mt-3 rounded-xl border border-red-200 bg-red-50 px-3.5 py-2.5 text-xs text-red-800">
              {authError}
            </div>
          )}

          <div className="mt-5 flex flex-wrap items-center gap-2.5">
            <button
              type="button"
              onClick={() => void recheckAccess()}
              className="inline-flex flex-1 min-h-[40px] items-center justify-center gap-2 rounded-xl bg-[#004A70] px-4 py-2 text-xs font-semibold text-white hover:bg-[#003856] transition-colors whitespace-nowrap"
            >
              <RefreshCw className="h-3.5 w-3.5" />
              Kiểm tra lại quyền
            </button>
            <button
              type="button"
              onClick={() => void signOutUser()}
              className="inline-flex min-h-[40px] items-center justify-center gap-2 rounded-xl border border-[#D2DDE6] bg-white px-4 py-2 text-xs font-semibold text-[#004A70] hover:bg-[#EDF4F8] transition-colors whitespace-nowrap"
            >
              <LogOut className="h-3.5 w-3.5 text-[#F26522]" />
              Đổi tài khoản
            </button>
          </div>

          <button
            type="button"
            onClick={() =>
              enterLocalFallbackMode(
                'Tài khoản chưa được cấp quyền trên kho Firebase nhóm. Đang dùng tạm dữ liệu cục bộ trên trình duyệt.'
              )
            }
            className="mt-2.5 flex w-full min-h-[40px] items-center justify-center gap-2 rounded-xl border border-[#FED7AA] bg-[#FFF4ED] px-4 py-2 text-xs font-semibold text-[#9A3412] hover:bg-[#FFEDD5] transition-colors"
          >
            <HardDrive className="h-3.5 w-3.5" />
            <span>Tiếp tục làm việc bằng dữ liệu cục bộ trên máy</span>
          </button>
        </div>
      </div>
    );
  }

  return <>{children}</>;
}
