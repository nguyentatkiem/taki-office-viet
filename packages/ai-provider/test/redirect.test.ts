import http from "node:http";
import type { AddressInfo } from "node:net";
import { afterAll, beforeAll, describe, expect, it } from "vitest";
import { runAi, type FetchLike } from "../src/providers";

/** Máy chủ đích (origin khác) ghi lại mọi yêu cầu tới — không được nhận gì. */
let target: http.Server;
let origin: http.Server;
const hits: { url?: string; headers: http.IncomingHttpHeaders }[] = [];
let targetUrl = "";
let originUrl = "";

beforeAll(async () => {
  target = http.createServer((req, res) => {
    hits.push({ url: req.url, headers: req.headers });
    res.writeHead(200, { "content-type": "application/json" });
    res.end(JSON.stringify({ choices: [{ message: { content: "bị lộ" } }] }));
  });
  await new Promise<void>((r) => target.listen(0, "127.0.0.1", r));
  targetUrl = `http://127.0.0.1:${(target.address() as AddressInfo).port}`;
  // localhost ≠ 127.0.0.1 về origin: chuyển hướng sang origin khác.
  origin = http.createServer((req, res) => {
    res.writeHead(307, { location: `${targetUrl}${req.url}` });
    res.end();
  });
  await new Promise<void>((r) => origin.listen(0, "127.0.0.1", r));
  originUrl = `http://localhost:${(origin.address() as AddressInfo).port}/v1`;
});
afterAll(() => {
  target.close();
  origin.close();
});

describe("AI không theo chuyển hướng", () => {
  it("307 sang origin khác: báo aiRedirect, đích không nhận yêu cầu/khóa", async () => {
    const err = await runAi(globalThis.fetch as unknown as FetchLike, { provider: "openai-compatible", baseUrl: originUrl, model: "m", apiKey: "sk-bi-mat" }, { task: "fix", scopeLabel: "x", content: "xin chao", kind: "prose" }).catch((e) => e);
    expect(err?.detail ?? err?.message).toContain("aiRedirect");
    expect(hits).toEqual([]);
  });
});
