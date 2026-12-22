import { createWorkbookSessionWorkerServer } from "./worker.js";
import type { KernelMessageEndpoint } from "../../worker/protocol.js";
createWorkbookSessionWorkerServer(globalThis as unknown as KernelMessageEndpoint);
