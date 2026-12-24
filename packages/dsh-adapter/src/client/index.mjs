import loadingAsset from '../../../workspace/editor-loading.svg';
import { install, inject } from './plugin.mjs';
export { inject };

export function apply(ctx) { install(ctx, require('react'), { localDocuments: true, createPortal: require('react-dom').createPortal, loadingAsset }); }
