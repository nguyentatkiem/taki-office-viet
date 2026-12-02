import { useSyncExternalStore } from "react";
import { NO_POLICY, ORG_MANAGED_LABEL, setOrgDisabledCapabilities, type PolicyState } from "@taki/core";
import { Icon } from "./icons";

/**
 * Chính sách tổ chức phía renderer (ORG-01) — chỉ để HIỂN THỊ. Main mới là nơi chặn thật.
 * Shell nạp một lần lúc khởi động (taki.policy()) rồi gọi setOrgPolicy trước khi vẽ giao diện.
 */
let state: PolicyState = NO_POLICY;
const listeners = new Set<() => void>();

export function setOrgPolicy(next: PolicyState): void {
  state = next;
  setOrgDisabledCapabilities(next.policy.features?.disabled ?? []);
  for (const l of listeners) l();
}

export function getOrgPolicy(): PolicyState {
  return state;
}

export function useOrgPolicy(): PolicyState {
  return useSyncExternalStore(
    (l) => {
      listeners.add(l);
      return () => listeners.delete(l);
    },
    () => state,
  );
}

/** Nhãn “Do tổ chức quản lý” kèm biểu tượng khóa, đặt cạnh điều khiển bị khóa. */
export function OrgLock({ text = ORG_MANAGED_LABEL }: { text?: string }) {
  return (
    <span className="tk-orglock" title={text}>
      <Icon name="lock" size={14} /> {text}
    </span>
  );
}

export const ORG_DISABLED_TEXT = "Tổ chức của bạn đã tắt chức năng này.";

/** Lý do tắt nếu tổ chức đã tắt năng lực `id` (features.disabled); undefined nếu không. */
export function orgOff(id: string): string | undefined {
  return state.policy.features?.disabled?.includes(id) ? ORG_DISABLED_TEXT : undefined;
}
