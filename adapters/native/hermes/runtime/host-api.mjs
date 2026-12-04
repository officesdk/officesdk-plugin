// Hermes dispatches the allowed methods through its authenticated local RPC handler.
export function Remote() {}
export class TypertRemoteService {
  constructor(ctx) { this.ctx = ctx; }
}
export class RemoteError extends Error {
  constructor(code, message, details) {
    super(message);
    Object.assign(this, {code, details});
  }
}
export const writableRoots = policy => [policy.root];
export function dshHomePath() { throw Error('Hermes must supply its profile data directory'); }
export const defineTool = spec => spec;
