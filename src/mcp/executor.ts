import { DynamicWorkerExecutor, type Executor } from "@cloudflare/codemode";
import type { Env } from "../types.js";
import { QuickJsWasmExecutor } from "./quickjs-executor.js";

export type ExecutorRuntimeKind = "dynamic-worker" | "quickjs-wasm";

export function getExecutorRuntimeKind(env: Env): ExecutorRuntimeKind {
  return env.LOADER ? "dynamic-worker" : "quickjs-wasm";
}

export function createCodeModeExecutor(env: Env): Executor {
  if (env.LOADER) {
    return new DynamicWorkerExecutor({
      loader: env.LOADER,
      globalOutbound: null,
      timeout: 30_000,
    });
  }
  return new QuickJsWasmExecutor({
    timeoutMs: 25_000,
    memoryLimitBytes: 32 * 1024 * 1024,
  });
}
