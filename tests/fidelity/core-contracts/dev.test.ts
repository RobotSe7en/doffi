import { readFile } from "node:fs/promises";
import { resolveLocalBrowserOptions } from "../../../scripts/playwright.mjs";
import type { DevelopmentRenderRequest } from "@doffi/node/dev";
import { createServer, request } from "node:http";
import type { ClientRequest, Server } from "node:http";
import { afterEach, expect, test } from "vitest";
import { createDevelopmentConversionMiddleware, runConversionProcess } from "@doffi/node/dev";

const servers: Server[] = [];
async function server(timeoutMs = 200, allowedHost?: string, allowedPort?: number): Promise<{ port: number; started: Promise<void> }> {
  let started: () => void = () => {};
  const seen = new Promise<void>((resolve) => { started = resolve; });
  let middleware: ReturnType<typeof createDevelopmentConversionMiddleware>;
  const instance = createServer((req, res) => { started(); middleware(req, res, () => { res.statusCode = 404; res.end(); }); }); servers.push(instance);
  await new Promise<void>((resolve) => instance.listen(0, "127.0.0.1", resolve));
  const address = instance.address(); if (!address || typeof address === "string") throw new Error("Missing test address.");
  middleware = createDevelopmentConversionMiddleware({ timeoutMs, maxConcurrency: 1, ...(allowedHost ? { allowedOrigins: ["http://" + allowedHost + ":" + (allowedPort ?? address.port)] } : {}) });
  return { port: address.port, started: seen };
}
function send(port: number, headers: Record<string,string> = {}, body = "{bad}", end = true): { client: ClientRequest; response: Promise<number> } {
  let client: ClientRequest;
  const response = new Promise<number>((resolve, reject) => {
    client = request({ hostname: "127.0.0.1", port, path: "/__doffi/convert", method: "POST",
      headers: { Host: "localhost:" + port, Origin: "http://localhost:" + port, "Content-Type": "application/json", "X-Doffi-Dev": "1", ...headers },
    }, (value) => { value.resume(); value.once("end", () => resolve(value.statusCode!)); });
    client.once("error", reject); client.write(body); if (end) client.end();
  });
  return { client: client!, response };
}
afterEach(async () => { for (const item of servers.splice(0)) { item.closeAllConnections(); await new Promise<void>((resolve) => item.close(() => resolve())); } });

test("the standalone development adapter rejects rebinding hosts, wrong scheme and cross-origin requests", async () => {
  const { port } = await server();
  expect(await send(port, { Host: "attacker.example:" + port, Origin: "http://attacker.example:" + port }).response).toBe(403);
  expect(await send(port, { Origin: "https://localhost:" + port }).response).toBe(403);
  expect(await send(port, { Origin: "http://localhost:1" }).response).toBe(403);
  expect(await send(port).response).toBe(400);
});
test("upload deadlines release capacity even when the request body never ends", async () => {
  const { port, started } = await server(), upload = send(port, {}, "{", false);
  try {
    await started;
    expect(await send(port).response).toBe(429);
    expect(await upload.response).toBe(504);
    expect(await send(port).response).toBe(400);
  } finally { upload.client.destroy(); }
});
test("native v3 render requests enforce host byte quotas before starting a child", async () => {
  await expect(runConversionProcess({ format: "pdf", input: { bytesBase64: Buffer.from("PK-too-large").toString("base64") } }, { maxInputBytes: 1 })).rejects.toMatchObject({ code: "ResourceLimitExceeded" });
});
test("remote development hosts require an exact configured origin and the actual listening port", async () => {
  const { port } = await server(200, "office.test");
  expect(await send(port, { Host: "office.test:" + port, Origin: "http://office.test:" + port }).response).toBe(400);
  expect(await send(port, { Host: "office.test:" + port, Origin: "" }).response).toBe(403);
  expect(await send(port, { Host: "office.test:" + port, Origin: "http://attacker.test:" + port }).response).toBe(403);
  expect(await send(port, { Host: "attacker.test:" + port, Origin: "http://attacker.test:" + port }).response).toBe(403);
  const wrong = await server(200, "office.test", 1);
  expect(await send(wrong.port, { Host: "office.test:1", Origin: "http://office.test:1" }).response).toBe(403);
});
test.each(["*", "http://*.office.test", "file:///tmp/doc", "https://user:password@office.test", "http://office.test/private", "http://office.test?next=evil"])("development origins reject ambiguous authority: %s", (origin) => {
  expect(() => createDevelopmentConversionMiddleware({ allowedOrigins: [origin] })).toThrowError(expect.objectContaining({ code: "InvalidRequest" }));
});

test.each([
  { format: "pdf", envelope: { format: "broken" } },
  { format: "pdf", input: { bytesBase64: Buffer.from("{broken package").toString("base64") } },
])("malformed package requests return HTTP 400 and a normalized conversion error: %j", async body => {
  const { port } = await server(10000);
  const response = await fetch(`http://127.0.0.1:${port}/__doffi/convert`, { method: "POST", headers: { Origin: "http://127.0.0.1:" + port, "Content-Type": "application/json", "X-Doffi-Dev": "1" }, body: JSON.stringify(body) });
  expect(response.status).toBe(400);
  expect(await response.json()).toMatchObject({ error: { code: "InvalidRequest" } });
});

test("conversion processes keep a small input budget independent of their larger PNG output", async () => {
  const bytes = await readFile(new URL("../../../examples/docx/01-text-numbering.docx", import.meta.url));
  const request: DevelopmentRenderRequest = { format: "png", pageIndex: 0, scale: 4, input: { bytesBase64: bytes.toString("base64") } };
  const result = await runConversionProcess(request, { ...resolveLocalBrowserOptions(), maxInputBytes: 64 * 1024, maxOutputBytes: 4 * 1024 * 1024, timeoutMs: 30000 });
  expect(Buffer.from(result.output.bytesBase64, "base64").length).toBeGreaterThan(64 * 1024);
});
