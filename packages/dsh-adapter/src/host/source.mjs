import { workspaceLocation } from './workspace-scope.mjs';
import { fromWorkspaceFile } from './errors.mjs';

/** Translate the host file protocol and errors at the SourceProvider boundary. */
export function createSource(workspaceFiles) {
  return {
    async stat(scope, path, signal) {
      try { return await workspaceFiles.stat(scope, workspaceLocation(scope, path), signal); } catch (error) { throw fromWorkspaceFile(error); }
    },
    async readBytes(scope, path, options, signal) {
      try { return await workspaceFiles.readBytes(scope, workspaceLocation(scope, path, options), options, signal); } catch (error) { throw fromWorkspaceFile(error); }
    },
  };
}
