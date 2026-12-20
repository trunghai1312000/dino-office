import { Component, type ErrorInfo, type ReactNode } from "react";
import { AlertTriangle, RotateCcw } from "lucide-react";

interface Props {
  children: ReactNode;
  resetKey?: string;
}

interface State {
  hasError: boolean;
  message: string;
}

export class ErrorBoundary extends Component<Props, State> {
  state: State = {
    hasError: false,
    message: "",
  };

  static getDerivedStateFromError(error: Error): State {
    return {
      hasError: true,
      message: error?.message || "Đã xảy ra lỗi không mong muốn khi hiển thị giao diện.",
    };
  }

  componentDidUpdate(prevProps: Props) {
    if (this.state.hasError && prevProps.resetKey !== this.props.resetKey) {
      this.setState({ hasError: false, message: "" });
    }
  }

  componentDidCatch(error: Error, info: ErrorInfo) {
    console.error("VN-Office ErrorBoundary:", error, info);
  }

  handleReset = () => {
    this.setState({ hasError: false, message: "" });
  };

  render() {
    if (this.state.hasError) {
      return (
        <div className="flex flex-1 items-center justify-center p-8 bg-workspace-bg">
          <div className="max-w-md w-full bg-white border border-workspace-border rounded-xl p-6 text-center shadow-card">
            <div className="mx-auto w-12 h-12 rounded-xl bg-red-50 text-status-danger flex items-center justify-center mb-4">
              <AlertTriangle className="w-6 h-6" />
            </div>
            <h2 className="text-base font-semibold text-workspace-ink">
              Không thể tải vùng làm việc
            </h2>
            <p className="mt-1.5 text-sm text-workspace-muted">
              {this.state.message}
            </p>
            <button
              type="button"
              onClick={this.handleReset}
              className="mt-5 inline-flex items-center gap-2 h-9 px-4 rounded-lg bg-workspace-primary text-white text-sm font-medium hover:bg-workspace-primary-hover transition-colors"
            >
              <RotateCcw className="w-4 h-4" />
              Tải lại vùng làm việc
            </button>
          </div>
        </div>
      );
    }

    return this.props.children;
  }
}
