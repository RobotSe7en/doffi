import { defineConfig } from "vitest/config";

export default defineConfig({
  test: {
    environment: "node",
    maxWorkers: 2,
    testTimeout: 120_000,
    hookTimeout: 120_000,
    clearMocks: true,
    projects: [
      { extends: true, test: { name: "fidelity", include: ["tests/fidelity/**/*.test.ts"] } },
      { extends: true, test: { name: "perf-kernel", include: ["tests/performance/kernel/**/*.test.ts"] } },
    ],
  },
});
