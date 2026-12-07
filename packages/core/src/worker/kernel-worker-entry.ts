import { createKernelWorkerServer } from "./kernel-worker-server.js";
import type { KernelMessageEndpoint } from "./protocol.js";

// Only this static entry installs listeners. Importing the core library is inert.
createKernelWorkerServer(globalThis as unknown as KernelMessageEndpoint);
