import { EventEmitter } from "node:events";
import { describe, expect, it, vi } from "vitest";

/** utilityProcess giả: trả lời mỗi lệnh sau 20 ms; đếm số tiến trình đang sống. */
const alive = { n: 0, max: 0, envs: [] as NodeJS.ProcessEnv[], args: [] as string[][] };
vi.mock("electron", () => ({
  app: { isPackaged: true, getAppMetrics: () => [] },
  utilityProcess: {
    fork(_file: string, args: string[], opts: { env: NodeJS.ProcessEnv }) {
      alive.n++;
      alive.max = Math.max(alive.max, alive.n);
      alive.envs.push(opts.env);
      alive.args.push(args);
      const c = new EventEmitter() as EventEmitter & { pid: number; stderr: EventEmitter; postMessage(m: { id: number }): void; kill(): void };
      c.pid = 1;
      c.stderr = new EventEmitter();
      let dead = false;
      c.postMessage = (m) => setTimeout(() => !dead && c.emit("message", { id: m.id, reply: "ok" }), 20);
      c.kill = () => {
        if (dead) return;
        dead = true;
        alive.n--;
        setTimeout(() => c.emit("exit", 0), 1);
      };
      return c;
    },
  },
}));

const opts = { name: "t", heapMb: 256, rssMb: 1000, opTimeoutMs: 5000, errors: { timeout: "t.timeout", tooLarge: "t.tooLarge", died: "t.died" } };

describe("utility-host", () => {
  it("200 việc cùng lúc → tối đa MAX_CHILDREN tiến trình, đều xong, hàng đợi trống", async () => {
    const { startUtility, MAX_CHILDREN, utilityLoad } = await import("../src/main/utility-host");
    const jobs = Array.from({ length: 200 }, async () => {
      const r = startUtility("/x.cjs", opts);
      try {
        return await r.call<string>({});
      } finally {
        r.close();
      }
    });
    const res = await Promise.all(jobs);
    expect(res.every((x) => x === "ok")).toBe(true);
    expect(alive.max).toBeLessThanOrEqual(MAX_CHILDREN);
    expect(utilityLoad()).toEqual({ running: 0, waiting: 0 });
    expect(alive.args[0]).toEqual(["--taki-heap-mb=256"]);
  });
  it("đóng khi còn xếp hàng: lệnh bị từ chối, chỗ được trả", async () => {
    const { startUtility, MAX_CHILDREN, utilityLoad } = await import("../src/main/utility-host");
    const hold = Array.from({ length: MAX_CHILDREN }, () => startUtility("/x.cjs", opts));
    const queued = startUtility("/x.cjs", opts);
    const p = queued.call({});
    queued.close();
    await expect(p).rejects.toMatchObject({ detail: "t.died" });
    hold.forEach((h) => h.close());
    await new Promise((r) => setTimeout(r, 10));
    expect(utilityLoad()).toEqual({ running: 0, waiting: 0 });
  });
  it("tiến trình con chỉ nhận biến môi trường tối thiểu (không khóa API, NODE_OPTIONS)", async () => {
    const { childEnv } = await import("../src/main/utility-host");
    const env = childEnv({ PATH: "/bin", HOME: "/h", OPENAI_API_KEY: "sk-x", NODE_OPTIONS: "--max-old-space-size=99999", TAKI_TOKEN: "t" });
    expect(env).toEqual({ PATH: "/bin", HOME: "/h" });
    expect(alive.envs.every((e) => !("NODE_OPTIONS" in e) && !Object.keys(e).some((k) => /KEY|TOKEN|SECRET/i.test(k)))).toBe(true);
  });
});
