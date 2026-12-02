export class RpcTarget {}
export class WorkerEntrypoint<Env = unknown, Props = unknown> {
  protected ctx: unknown;
  protected env: Env;
  constructor(ctx: unknown, env: Env) {
    this.ctx = ctx;
    this.env = env;
  }
}
export class DurableObject<Env = unknown> {
  protected ctx: unknown;
  protected env: Env;
  constructor(ctx: unknown, env: Env) {
    this.ctx = ctx;
    this.env = env;
  }
}
export class EmailMessage {
  constructor(
    public from: string,
    public to: string,
    public raw: ReadableStream | string
  ) {}
}
export const env = {};
