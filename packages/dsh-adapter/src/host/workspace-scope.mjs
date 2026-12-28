import { isAbsolute, resolve } from 'node:path';
import { SuiteError } from '../../../core/src/index.mjs';

// 0.4 binds the session to an execution host. Never reinterpret remote paths
// as local paths, or choose an arbitrary working directory for relative writes.
export function localScope(scope) {
  if (!scope || !('roots' in scope)) return scope;
  const roots = scope.roots;
  const root = Array.isArray(roots) && roots.length === 1 && roots[0];
  if (root?.host?.kind !== 'local' || typeof root.rootDir !== 'string' ||
      !isAbsolute(root.rootDir) || root.rootDir.includes('\0') ||
      (scope.workspaceRoot !== undefined && scope.workspaceRoot !== root.rootDir)) {
    throw new SuiteError('forbidden', 'OfficeSDK requires a single local Session workspace.');
  }
  return { ...scope, workspaceRoot: root.rootDir };
}

// 0.2/0.3 use plain paths. 0.4 requires an absolute location, except for
// sibling resources where the host resolves the relative path against baseFile.
export function workspaceLocation(scope, path, options) {
  if (!('roots' in scope)) return path;
  const { workspaceRoot } = localScope(scope);
  if (typeof path !== 'string' || !path || path.includes('\0')) throw new SuiteError('invalid-path', 'Invalid workspace file path.');
  return { path: options?.baseFile !== undefined || isAbsolute(path) ? path : resolve(workspaceRoot, path) };
}
