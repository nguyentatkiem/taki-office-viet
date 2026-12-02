import { Component, useEffect, useState, type ReactNode } from "react";
import type { ToolHost, ToolModule } from "@taki/ui";
import { loadTool } from "./tools";

class Boundary extends Component<{ children: ReactNode }, { error: Error | null }> {
  override state = { error: null as Error | null };
  static getDerivedStateFromError(error: Error) {
    return { error };
  }
  override render() {
    if (this.state.error)
      return (
        <div className="sh-crash" role="alert">
          <h2>Công cụ gặp lỗi.</h2>
          <pre>{String(this.state.error.message).slice(0, 400)}</pre>
        </div>
      );
    return this.props.children;
  }
}

export function ToolPane({ toolId, host, active, args }: { toolId: string; host: ToolHost; active: boolean; args?: Record<string, string> }) {
  const [mod, setMod] = useState<ToolModule | null>(null);
  const [err, setErr] = useState<string | null>(null);
  useEffect(() => {
    let alive = true;
    loadTool(toolId).then(
      (m) => alive && setMod(m),
      (e) => alive && setErr(String(e?.message ?? e)),
    );
    return () => {
      alive = false;
    };
  }, [toolId]);
  if (err) return <div className="sh-crash">Không nạp được công cụ: {err}</div>;
  if (!mod) return <div className="sh-loading">Đang mở…</div>;
  return (
    <div className="sh-tool">
      <Boundary>
        <mod.Component host={host} active={active} args={args} />
      </Boundary>
    </div>
  );
}
