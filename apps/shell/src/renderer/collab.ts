import type { CollabCheck, ForeignLock, OpenMode } from "../shared/api";
import type { ConfirmRequest } from "./dialogs";

/** COLLAB-01 · văn bản và lựa chọn khi tệp đang được người khác sửa (docs/P2_DAC_TA.md §4). */

const APP_NAME: Record<ForeignLock["kind"], string> = { taki: "TAKI Office", office: "Microsoft Office", libreoffice: "LibreOffice" };

function hhmm(t: number): string {
  const d = new Date(t);
  const now = new Date();
  const time = d.toLocaleTimeString("vi-VN", { hour: "2-digit", minute: "2-digit" });
  return d.toDateString() === now.toDateString() ? time : `${time} ${d.toLocaleDateString("vi-VN")}`;
}

/** "Đang được Trần B sửa từ 09:12 (máy KT-02)". */
export function lockText(lock: ForeignLock): string {
  let s = `Đang được ${lock.user} sửa`;
  if (lock.since) s += ` từ ${hhmm(lock.since)}`;
  const extra = [lock.device ? `máy ${lock.device}` : "", lock.kind !== "taki" ? APP_NAME[lock.kind] : ""].filter(Boolean).join(", ");
  return extra ? `${s} (${extra})` : s;
}

/** Chữ ngắn cho thanh trạng thái: "Trần B đang sửa". */
export function presenceText(lock: ForeignLock): string {
  return `${lock.user} đang sửa`;
}

export function lockConfirm(name: string, c: CollabCheck): Omit<ConfirmRequest, "resolve"> {
  const buttons: ConfirmRequest["buttons"] = [
    { id: "readOnly", label: "Mở chỉ đọc", primary: true },
    { id: "copy", label: "Mở bản sao" },
  ];
  if (!c.enforce) buttons.push({ id: "edit", label: "Vẫn sửa", danger: true });
  const tail = c.enforce
    ? "Tổ chức yêu cầu chờ người đó đóng tệp trước khi sửa."
    : "Nếu vẫn sửa, hai người có thể ghi đè thay đổi của nhau — ứng dụng sẽ hỏi lại khi phát hiện tệp đã bị lưu bởi người khác.";
  return { title: `“${name}” đang được sửa`, message: `${lockText(c.lock!)}.\n\n${tail}`, buttons };
}

/**
 * Hỏi cách mở cho từng tệp đang bị khóa. Trả về đường dẫn còn mở và cách mở; tệp người dùng hủy bị bỏ.
 */
export async function chooseOpenModes(
  paths: string[],
  checks: CollabCheck[],
  ask: (req: Omit<ConfirmRequest, "resolve">) => Promise<string | null>,
): Promise<{ paths: string[]; modes: Record<string, OpenMode> }> {
  const modes: Record<string, OpenMode> = {};
  const keep: string[] = [];
  for (const p of paths) {
    const c = checks.find((x) => x.path === p);
    if (!c?.lock) {
      keep.push(p);
      continue;
    }
    const name = p.split(/[\\/]/).pop() ?? p;
    const r = await ask(lockConfirm(name, c));
    if (r !== "readOnly" && r !== "copy" && !(r === "edit" && !c.enforce)) continue;
    modes[p] = r;
    keep.push(p);
  }
  return { paths: keep, modes };
}
