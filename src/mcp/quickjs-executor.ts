import {
  normalizeCode,
  type ExecuteOptions,
  type ExecuteResult,
  type Executor,
  type ResolvedProvider,
} from "@cloudflare/codemode";
import {
  newQuickJSWASMModuleFromVariant,
  newVariant,
  type QuickJSWASMModule,
} from "quickjs-emscripten-core";
import RELEASE_SYNC from "@jitl/quickjs-ng-wasmfile-release-sync";
import wasmModule from "../../node_modules/@jitl/quickjs-ng-wasmfile-release-sync/dist/emscripten-module.wasm";

let cachedQuickJS: Promise<QuickJSWASMModule> | null = null;

function getQuickJSModule(): Promise<QuickJSWASMModule> {
  if (!cachedQuickJS) {
    const isCompiledModule =
      typeof WebAssembly !== "undefined" &&
      wasmModule instanceof WebAssembly.Module;
    const variant = isCompiledModule
      ? newVariant(RELEASE_SYNC, { wasmModule })
      : RELEASE_SYNC;
    cachedQuickJS = newQuickJSWASMModuleFromVariant(variant);
  }
  return cachedQuickJS;
}

export interface QuickJsWasmExecutorOptions {
  /** Max wall-clock execution time in ms (default: 25000). */
  timeoutMs?: number;
  /** Max QuickJS heap memory in bytes (default: 32 MB). */
  memoryLimitBytes?: number;
  /** Max stack size in bytes (default: 512 KB). */
  maxStackSizeBytes?: number;
}

function toProviders(
  providersOrFns:
    | ResolvedProvider[]
    | Record<string, (...args: unknown[]) => Promise<unknown>>
): ResolvedProvider[] {
  if (Array.isArray(providersOrFns)) return providersOrFns;
  return [{ name: "codemode", fns: providersOrFns }];
}

/**
 * Free-tier-compatible Code Mode Executor backed by QuickJS-NG WebAssembly.
 * Runs LLM-generated JavaScript in an isolated QuickJS runtime with zero network
 * or filesystem access; the only external capabilities are the host tool functions
 * bridged under each provider namespace (e.g. `codemode.*`).
 */
export class QuickJsWasmExecutor implements Executor {
  private readonly timeoutMs: number;
  private readonly memoryLimitBytes: number;
  private readonly maxStackSizeBytes: number;

  constructor(options: QuickJsWasmExecutorOptions = {}) {
    this.timeoutMs = options.timeoutMs ?? 25_000;
    this.memoryLimitBytes = options.memoryLimitBytes ?? 32 * 1024 * 1024;
    this.maxStackSizeBytes = options.maxStackSizeBytes ?? 512 * 1024;
  }

  async execute(
    code: string,
    providersOrFns:
      | ResolvedProvider[]
      | Record<string, (...args: unknown[]) => Promise<unknown>>,
    _options?: ExecuteOptions
  ): Promise<ExecuteResult> {
    const logs: string[] = [];
    const providers = toProviders(providersOrFns);
    const normalized = normalizeCode(code);

    const QuickJS = await getQuickJSModule();
    const runtime = QuickJS.newRuntime();
    runtime.setMemoryLimit(this.memoryLimitBytes);
    runtime.setMaxStackSize(this.maxStackSizeBytes);

    const deadline = Date.now() + this.timeoutMs;
    runtime.setInterruptHandler(() => Date.now() > deadline);

    const vm = runtime.newContext();
    let disposed = false;

    const drainJobs = (): void => {
      if (disposed) return;
      while (runtime.hasPendingJob()) {
        const res = runtime.executePendingJobs();
        if (res.error) {
          res.error.dispose();
          break;
        }
      }
    };

    try {
      // Bridge console.log/warn/error into logs array
      const logFn = vm.newFunction("__hostLog", (levelHandle, msgHandle) => {
        const level = vm.getString(levelHandle);
        const msg = vm.getString(msgHandle);
        logs.push(level === "log" ? msg : `[${level}] ${msg}`);
      });
      vm.setProp(vm.global, "__hostLog", logFn);
      logFn.dispose();

      // Track pending host promises so we can settle them safely
      const pendingHostPromises = new Set<Promise<void>>();

      const dispatchFn = vm.newFunction(
        "__hostCall",
        (nsHandle, methodHandle, argsJsonHandle) => {
          const ns = vm.getString(nsHandle);
          const method = vm.getString(methodHandle);
          const argsJson = vm.getString(argsJsonHandle);

          const deferred = vm.newPromise();
          const provider = providers.find((p) => p.name === ns);
          const fn = provider?.fns[method];

          if (!fn) {
            const errHandle = vm.newError(`Unknown tool: ${ns}.${method}`);
            deferred.reject(errHandle);
            errHandle.dispose();
            deferred.settled.then(drainJobs);
            return deferred.handle;
          }

          let parsedArgs: unknown[];
          try {
            const parsed = JSON.parse(argsJson) as unknown;
            parsedArgs = Array.isArray(parsed) ? parsed : [parsed];
          } catch {
            parsedArgs = [];
          }

          const hostPromise = Promise.resolve()
            .then(() => fn(...parsedArgs))
            .then(
              (result) => {
                if (disposed) return;
                const serialized = JSON.stringify(result === undefined ? null : result);
                const strHandle = vm.newString(serialized);
                deferred.resolve(strHandle);
                strHandle.dispose();
                drainJobs();
              },
              (err: unknown) => {
                if (disposed) return;
                const message = err instanceof Error ? err.message : String(err);
                const errHandle = vm.newError(message);
                deferred.reject(errHandle);
                errHandle.dispose();
                drainJobs();
              }
            )
            .finally(() => {
              pendingHostPromises.delete(hostPromise);
            });

          pendingHostPromises.add(hostPromise);
          return deferred.handle;
        }
      );
      vm.setProp(vm.global, "__hostCall", dispatchFn);
      dispatchFn.dispose();

      // Set up console & provider namespace proxies inside QuickJS
      const providerSetup = providers
        .map((provider) => {
          const methodNames = Object.keys(provider.fns);
          const methodsJson = JSON.stringify(methodNames);
          const nsName = JSON.stringify(provider.name);
          const prelude = provider.prelude ? `\n${provider.prelude}\n` : "";
          return `
            globalThis[${nsName}] = (function() {
              const target = {};
              for (const m of ${methodsJson}) {
                target[m] = async function(...args) {
                  const raw = await __hostCall(${nsName}, m, JSON.stringify(args));
                  return JSON.parse(raw);
                };
              }
              return target;
            })();
            ${prelude}
          `;
        })
        .join("\n");

      const bootstrap = `
        globalThis.console = {
          log: (...a) => __hostLog("log", a.map(x => typeof x === "string" ? x : JSON.stringify(x)).join(" ")),
          info: (...a) => __hostLog("info", a.map(x => typeof x === "string" ? x : JSON.stringify(x)).join(" ")),
          warn: (...a) => __hostLog("warn", a.map(x => typeof x === "string" ? x : JSON.stringify(x)).join(" ")),
          error: (...a) => __hostLog("error", a.map(x => typeof x === "string" ? x : JSON.stringify(x)).join(" ")),
        };
        ${providerSetup}
      `;

      const bootRes = vm.evalCode(bootstrap, "bootstrap.js");
      if (bootRes.error) {
        const errObj = vm.dump(bootRes.error);
        bootRes.error.dispose();
        return {
          result: undefined,
          error: `Sandbox bootstrap failed: ${formatQuickJsError(errObj)}`,
          logs,
        };
      }
      bootRes.value.dispose();

      // Evaluate and invoke the normalized async arrow function
      const runner = `
        (async () => {
          const __fn = (${normalized});
          const __out = await __fn();
          return JSON.stringify(__out === undefined ? null : __out);
        })()
      `;

      const evalRes = vm.evalCode(runner, "codemode.js");
      if (evalRes.error) {
        const errObj = vm.dump(evalRes.error);
        evalRes.error.dispose();
        return {
          result: undefined,
          error: formatQuickJsError(errObj),
          logs,
        };
      }

      const promiseHandle = evalRes.value;
      drainJobs();

      // Convert QuickJS promise into a host Promise and wait with timeout
      const nativePromise = vm.resolvePromise(promiseHandle);
      promiseHandle.dispose();
      drainJobs();

      const remainingMs = Math.max(100, deadline - Date.now());
      const settled = await Promise.race([
        nativePromise,
        new Promise<never>((_, reject) =>
          setTimeout(
            () => reject(new Error(`Execution timed out after ${this.timeoutMs}ms`)),
            remainingMs
          )
        ),
      ]);

      if (settled.error) {
        const errObj = vm.dump(settled.error);
        settled.error.dispose();
        return {
          result: undefined,
          error: formatQuickJsError(errObj),
          logs,
        };
      }

      const jsonStr = vm.getString(settled.value);
      settled.value.dispose();
      const parsedResult = jsonStr ? (JSON.parse(jsonStr) as unknown) : null;
      return { result: parsedResult, logs };
    } catch (error) {
      return {
        result: undefined,
        error: error instanceof Error ? error.message : String(error),
        logs,
      };
    } finally {
      disposed = true;
      vm.dispose();
      runtime.dispose();
    }
  }
}

function formatQuickJsError(errObj: unknown): string {
  if (typeof errObj === "string") return errObj;
  if (errObj && typeof errObj === "object") {
    const rec = errObj as { name?: string; message?: string; stack?: string };
    if (rec.message) {
      return rec.name ? `${rec.name}: ${rec.message}` : rec.message;
    }
    return JSON.stringify(errObj);
  }
  return String(errObj);
}
