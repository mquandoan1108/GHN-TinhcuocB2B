import React from 'react';
import { AlertTriangle, RotateCcw } from 'lucide-react';
import type { FirestoreErrorInfo } from '../firebase';

interface ErrorBoundaryState {
  hasError: boolean;
  errorMessage: string;
  parsedInfo: FirestoreErrorInfo | null;
}

export class ErrorBoundary extends React.Component<
  { children: React.ReactNode },
  ErrorBoundaryState
> {
  constructor(props: { children: React.ReactNode }) {
    super(props);
    this.state = {
      hasError: false,
      errorMessage: '',
      parsedInfo: null,
    };
  }

  static getDerivedStateFromError(error: Error): ErrorBoundaryState {
    let parsedInfo: FirestoreErrorInfo | null = null;
    try {
      const candidate = JSON.parse(error.message) as FirestoreErrorInfo;
      if (candidate && typeof candidate.error === 'string' && 'operationType' in candidate) {
        parsedInfo = candidate;
      }
    } catch {
      // plain runtime error
    }
    return {
      hasError: true,
      errorMessage: error.message || 'Đã xảy ra lỗi không mong muốn.',
      parsedInfo,
    };
  }

  render() {
    if (!this.state.hasError) {
      return this.props.children;
    }

    const rawError = this.state.parsedInfo?.error ?? this.state.errorMessage;
    const isQuotaError = rawError.toLowerCase().includes('quota exceeded');
    const isPermissionError =
      rawError.toLowerCase().includes('insufficient permissions') ||
      rawError.toLowerCase().includes('permission_denied');

    return (
      <div className="min-h-screen bg-[#F7F9FB] flex items-center justify-center p-4">
        <div className="w-full max-w-lg rounded-2xl border border-[#E5ECF2] bg-white p-6 shadow-sm">
          <div className="flex items-start gap-3">
            <span className="flex h-10 w-10 shrink-0 items-center justify-center rounded-xl bg-[#FFF4ED] text-[#F26522]">
              <AlertTriangle className="h-5 w-5" />
            </span>
            <div className="min-w-0 flex-1">
              <h1 className="font-display text-lg font-bold text-[#004A70]">
                {isQuotaError
                  ? 'Đã vượt hạn mức lưu trữ Firebase hôm nay'
                  : isPermissionError
                  ? 'Không đủ quyền thao tác dữ liệu nhóm'
                  : 'Ứng dụng gặp sự cố kết nối dữ liệu'}
              </h1>
              <p className="mt-1.5 text-sm leading-relaxed text-[#475569]">
                {isQuotaError
                  ? 'Hạn mức đọc/ghi miễn phí của Firestore đã tạm hết và sẽ tự đặt lại vào ngày hôm sau.'
                  : isPermissionError
                  ? 'Tài khoản hiện tại chưa được cấp quyền hoặc phiên đăng nhập đã thay đổi. Vui lòng kiểm tra lại quyền thành viên hoặc tải lại trang.'
                  : 'Đã phát sinh lỗi khi đồng bộ dữ liệu với Firebase. Vui lòng tải lại ứng dụng để thử lại.'}
              </p>

              {this.state.parsedInfo && (
                <div className="mt-3 rounded-xl border border-[#E5ECF2] bg-[#F7F9FB] p-3 text-xs text-[#475569]">
                  <div>
                    <span className="font-semibold text-[#004A70]">Thao tác:</span>{' '}
                    <span className="font-mono">{this.state.parsedInfo.operationType}</span>
                  </div>
                  {this.state.parsedInfo.path && (
                    <div className="mt-1 truncate">
                      <span className="font-semibold text-[#004A70]">Đường dẫn:</span>{' '}
                      <span className="font-mono">{this.state.parsedInfo.path}</span>
                    </div>
                  )}
                </div>
              )}

              <button
                type="button"
                onClick={() => window.location.reload()}
                className="mt-5 inline-flex min-h-[40px] items-center gap-2 rounded-xl bg-[#004A70] px-4 py-2 text-sm font-semibold text-white hover:bg-[#003856] transition-colors"
              >
                <RotateCcw className="h-4 w-4" />
                Tải lại ứng dụng
              </button>
            </div>
          </div>
        </div>
      </div>
    );
  }
}
