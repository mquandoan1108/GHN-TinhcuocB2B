import { useCallback, useEffect, useState } from 'react';
import {
  AlertTriangle,
  CheckCircle2,
  Loader2,
  ShieldCheck,
  Trash2,
  UserPlus,
  X,
} from 'lucide-react';
import {
  collection,
  deleteDoc,
  doc,
  getDocs,
  limit,
  query,
  serverTimestamp,
  setDoc,
  updateDoc,
} from 'firebase/firestore';
import {
  ALLOWED_EMAIL_MAX_LENGTH,
  ALLOWED_EMAIL_REGEX,
  auth,
  BOOTSTRAPPED_ADMIN_EMAILS,
  db,
  isBootstrappedAdminEmail,
  logFirestoreFallback,
  OperationType,
} from '../firebase';

interface AllowedMemberRecord {
  email: string;
  displayName?: string;
  role: 'admin' | 'member';
}

interface TeamMembersModalProps {
  isOpen: boolean;
  onClose: () => void;
}

export function TeamMembersModal({ isOpen, onClose }: TeamMembersModalProps) {
  const [members, setMembers] = useState<AllowedMemberRecord[]>([]);
  const [loading, setLoading] = useState(false);
  const [busy, setBusy] = useState(false);
  const [emailInput, setEmailInput] = useState('');
  const [displayNameInput, setDisplayNameInput] = useState('');
  const [roleInput, setRoleInput] = useState<'member' | 'admin'>('member');
  const [confirmDeleteEmail, setConfirmDeleteEmail] = useState<string | null>(null);
  const [feedback, setFeedback] = useState<{ type: 'ok' | 'err'; text: string } | null>(null);

  const loadMembers = useCallback(async () => {
    setLoading(true);
    try {
      const snap = await getDocs(query(collection(db, 'allowedMembers'), limit(200)));
      const loaded: AllowedMemberRecord[] = snap.docs.map((d) => {
        const data = d.data() as {
          email?: string;
          displayName?: string;
          role?: 'admin' | 'member';
        };
        return {
          email: data.email ?? d.id,
          displayName: data.displayName,
          role: data.role === 'admin' ? 'admin' : 'member',
        };
      });
      loaded.sort((a, b) => a.email.localeCompare(b.email));
      setMembers(loaded);
    } catch (error) {
      const { kind } = logFirestoreFallback(error, OperationType.LIST, 'allowedMembers');
      setFeedback({
        type: 'err',
        text:
          kind === 'permission'
            ? 'Không thể đọc danh sách thành viên do quy tắc Firestore trên máy chủ chưa được cập nhật cho tài khoản này.'
            : 'Không thể tải danh sách thành viên từ Firebase lúc này.',
      });
    } finally {
      setLoading(false);
    }
  }, []);

  useEffect(() => {
    if (isOpen) {
      setFeedback(null);
      setConfirmDeleteEmail(null);
      void loadMembers();
    }
  }, [isOpen, loadMembers]);

  if (!isOpen) return null;

  async function handleAddMember(e: React.FormEvent) {
    e.preventDefault();
    const normalizedEmail = emailInput.trim().toLowerCase();
    const normalizedName = displayNameInput.trim().slice(0, 120);

    if (
      !normalizedEmail ||
      normalizedEmail.length > ALLOWED_EMAIL_MAX_LENGTH ||
      !ALLOWED_EMAIL_REGEX.test(normalizedEmail)
    ) {
      setFeedback({
        type: 'err',
        text: 'Vui lòng nhập địa chỉ Gmail / Google email hợp lệ (tối đa 128 ký tự).',
      });
      return;
    }

    const uid = auth.currentUser?.uid;
    if (!uid) return;

    setBusy(true);
    setFeedback(null);
    const docPath = `allowedMembers/${normalizedEmail}`;
    try {
      const existing = members.find((m) => m.email === normalizedEmail);
      if (existing) {
        const updatePayload: Record<string, unknown> = {
          role: roleInput,
          updatedAt: serverTimestamp(),
        };
        if (normalizedName) {
          updatePayload.displayName = normalizedName;
        }
        await updateDoc(doc(db, 'allowedMembers', normalizedEmail), updatePayload);
        setFeedback({
          type: 'ok',
          text: `Đã cập nhật quyền cho ${normalizedEmail}.`,
        });
      } else {
        const createPayload: Record<string, unknown> = {
          email: normalizedEmail,
          role: roleInput,
          addedByUid: uid,
          createdAt: serverTimestamp(),
          updatedAt: serverTimestamp(),
        };
        if (normalizedName) {
          createPayload.displayName = normalizedName;
        }
        if (auth.currentUser?.email) {
          createPayload.addedByEmail = auth.currentUser.email.trim().toLowerCase().slice(0, 128);
        }
        await setDoc(doc(db, 'allowedMembers', normalizedEmail), createPayload);
        setFeedback({
          type: 'ok',
          text: `Đã cấp quyền truy cập cho ${normalizedEmail}.`,
        });
      }

      setEmailInput('');
      setDisplayNameInput('');
      setRoleInput('member');
      await loadMembers();
    } catch (error) {
      const { kind } = logFirestoreFallback(error, OperationType.WRITE, docPath);
      setFeedback({
        type: 'err',
        text:
          kind === 'permission'
            ? 'Không đủ quyền lưu thành viên trên máy chủ Firebase. Vui lòng kiểm tra quy tắc Firestore.'
            : 'Không thể lưu thay đổi thành viên lên Firebase lúc này.',
      });
    } finally {
      setBusy(false);
    }
  }

  async function handleRemoveMember(memberEmail: string) {
    setBusy(true);
    setFeedback(null);
    const docPath = `allowedMembers/${memberEmail}`;
    try {
      await deleteDoc(doc(db, 'allowedMembers', memberEmail));
      setConfirmDeleteEmail(null);
      setFeedback({
        type: 'ok',
        text: `Đã thu hồi quyền của ${memberEmail}.`,
      });
      await loadMembers();
    } catch (error) {
      const { kind } = logFirestoreFallback(error, OperationType.DELETE, docPath);
      setFeedback({
        type: 'err',
        text:
          kind === 'permission'
            ? 'Không đủ quyền xoá thành viên trên máy chủ Firebase.'
            : 'Không thể thu hồi quyền trên Firebase lúc này.',
      });
    } finally {
      setBusy(false);
    }
  }

  return (
    <div
      className="fixed inset-0 z-50 flex items-center justify-center bg-slate-900/40 p-4 backdrop-blur-[1px]"
      role="dialog"
      aria-modal="true"
      aria-labelledby="team-members-modal-title"
    >
      <div className="w-full max-w-xl rounded-2xl border border-[#E5ECF2] bg-white p-6 shadow-xl max-h-[90vh] flex flex-col">
        <div className="flex items-start justify-between gap-4 border-b border-[#E5ECF2] pb-4">
          <div>
            <h2
              id="team-members-modal-title"
              className="font-display text-lg font-bold text-[#004A70]"
            >
              Quản lý thành viên dùng chung
            </h2>
            <p className="mt-1 text-xs text-[#64748B]">
              Các email được cấp quyền có thể xem, học mới, sửa và xuất bảng kê từ kho Firebase chung.
            </p>
          </div>
          <button
            type="button"
            onClick={onClose}
            className="flex h-9 w-9 items-center justify-center rounded-xl text-[#475569] hover:bg-[#F7F9FB] hover:text-[#0F172A] transition-colors"
            aria-label="Đóng hộp thoại"
          >
            <X className="h-5 w-5" />
          </button>
        </div>

        <form onSubmit={handleAddMember} className="mt-4 rounded-xl border border-[#E5ECF2] bg-[#F7F9FB] p-4 space-y-3">
          <div className="grid grid-cols-1 sm:grid-cols-2 gap-3">
            <div>
              <label className="block text-xs font-semibold text-[#004A70]">
                Email Google của đồng nghiệp
              </label>
              <input
                type="email"
                value={emailInput}
                onChange={(e) => setEmailInput(e.target.value)}
                placeholder="vd: nhanvien@gmail.com"
                maxLength={ALLOWED_EMAIL_MAX_LENGTH}
                required
                className="mt-1 w-full rounded-xl border border-[#D2DDE6] bg-white px-3 py-2 text-sm text-[#0F172A] focus:border-[#004A70] focus:outline-none"
              />
            </div>
            <div>
              <label className="block text-xs font-semibold text-[#004A70]">
                Tên hiển thị (tuỳ chọn)
              </label>
              <input
                type="text"
                value={displayNameInput}
                onChange={(e) => setDisplayNameInput(e.target.value)}
                placeholder="Nguyễn Văn A"
                maxLength={120}
                className="mt-1 w-full rounded-xl border border-[#D2DDE6] bg-white px-3 py-2 text-sm text-[#0F172A] focus:border-[#004A70] focus:outline-none"
              />
            </div>
          </div>

          <div className="flex flex-wrap items-center justify-between gap-3">
            <div className="flex items-center gap-3 text-xs">
              <span className="font-semibold text-[#004A70]">Vai trò:</span>
              <label className="flex items-center gap-1.5 cursor-pointer text-[#334155]">
                <input
                  type="radio"
                  name="member-role"
                  checked={roleInput === 'member'}
                  onChange={() => setRoleInput('member')}
                  className="accent-[#004A70]"
                />
                Thành viên (xem & sửa hồ sơ)
              </label>
              <label className="flex items-center gap-1.5 cursor-pointer text-[#334155]">
                <input
                  type="radio"
                  name="member-role"
                  checked={roleInput === 'admin'}
                  onChange={() => setRoleInput('admin')}
                  className="accent-[#004A70]"
                />
                Quản trị viên
              </label>
            </div>

            <button
              type="submit"
              disabled={busy}
              className="inline-flex min-h-[38px] items-center gap-1.5 rounded-xl bg-[#F26522] px-4 py-1.5 text-xs font-semibold text-white hover:bg-[#DA5516] disabled:opacity-50 transition-colors whitespace-nowrap"
            >
              {busy ? <Loader2 className="h-3.5 w-3.5 animate-spin" /> : <UserPlus className="h-3.5 w-3.5" />}
              Cấp quyền
            </button>
          </div>
        </form>

        {feedback && (
          <div
            className={`mt-3 flex items-start gap-2 rounded-xl border px-3.5 py-2.5 text-xs ${
              feedback.type === 'ok'
                ? 'border-emerald-200 bg-emerald-50 text-emerald-900'
                : 'border-red-200 bg-red-50 text-red-900'
            }`}
          >
            {feedback.type === 'ok' ? (
              <CheckCircle2 className="mt-0.5 h-4 w-4 shrink-0 text-[#16A34A]" />
            ) : (
              <AlertTriangle className="mt-0.5 h-4 w-4 shrink-0 text-[#DC2626]" />
            )}
            <span>{feedback.text}</span>
          </div>
        )}

        <div className="mt-4 flex-1 overflow-y-auto space-y-2 pr-1">
          {BOOTSTRAPPED_ADMIN_EMAILS.map((adminEmail) => (
            <div
              key={adminEmail}
              className="flex items-center justify-between rounded-xl border border-[#E5ECF2] bg-[#EDF4F8]/60 px-3.5 py-2.5"
            >
              <div className="min-w-0">
                <div className="flex items-center gap-2">
                  <span className="font-mono text-xs font-semibold text-[#004A70] truncate">
                    {adminEmail}
                  </span>
                  <span className="inline-flex items-center gap-1 rounded-md bg-[#004A70] px-1.5 py-0.5 text-[10px] font-semibold text-white">
                    <ShieldCheck className="h-3 w-3" />
                    Chủ kho
                  </span>
                </div>
                <div className="text-[11px] text-[#64748B]">Quản trị viên mặc định</div>
              </div>
            </div>
          ))}

          {loading ? (
            <div className="flex items-center justify-center py-6 text-xs text-[#64748B]">
              <Loader2 className="mr-2 h-4 w-4 animate-spin text-[#004A70]" />
              Đang tải danh sách thành viên...
            </div>
          ) : members.filter((m) => !isBootstrappedAdminEmail(m.email)).length === 0 ? (
            <p className="py-4 text-center text-xs text-[#64748B]">
              Chưa có thành viên phụ nào được thêm. Nhập email Google phía trên để chia sẻ kho dữ liệu.
            </p>
          ) : (
            members
              .filter((m) => !isBootstrappedAdminEmail(m.email))
              .map((member) => (
                <div
                  key={member.email}
                  className="flex items-center justify-between gap-3 rounded-xl border border-[#E5ECF2] bg-white px-3.5 py-2.5"
                >
                  <div className="min-w-0">
                    <div className="flex items-center gap-2">
                      <span className="font-mono text-xs font-semibold text-[#0F172A] truncate">
                        {member.email}
                      </span>
                      <span
                        className={`rounded-md px-1.5 py-0.5 text-[10px] font-semibold ${
                          member.role === 'admin'
                            ? 'bg-[#004A70]/10 text-[#004A70]'
                            : 'bg-[#F7F9FB] text-[#475569] border border-[#E5ECF2]'
                        }`}
                      >
                        {member.role === 'admin' ? 'Quản trị' : 'Thành viên'}
                      </span>
                    </div>
                    {member.displayName && (
                      <div className="text-[11px] text-[#64748B] truncate">{member.displayName}</div>
                    )}
                  </div>

                  {confirmDeleteEmail === member.email ? (
                    <div className="flex items-center gap-1.5 shrink-0">
                      <button
                        type="button"
                        disabled={busy}
                        onClick={() => void handleRemoveMember(member.email)}
                        className="rounded-lg bg-[#DC2626] px-2.5 py-1 text-[11px] font-semibold text-white hover:bg-red-700"
                      >
                        Xoá quyền
                      </button>
                      <button
                        type="button"
                        disabled={busy}
                        onClick={() => setConfirmDeleteEmail(null)}
                        className="rounded-lg border border-[#D2DDE6] px-2 py-1 text-[11px] text-[#475569] hover:bg-[#F7F9FB]"
                      >
                        Huỷ
                      </button>
                    </div>
                  ) : (
                    <button
                      type="button"
                      onClick={() => setConfirmDeleteEmail(member.email)}
                      className="flex h-8 w-8 shrink-0 items-center justify-center rounded-lg text-[#64748B] hover:bg-red-50 hover:text-[#DC2626] transition-colors"
                      aria-label={`Thu hồi quyền của ${member.email}`}
                      title="Thu hồi quyền"
                    >
                      <Trash2 className="h-4 w-4" />
                    </button>
                  )}
                </div>
              ))
          )}
        </div>
      </div>
    </div>
  );
}
