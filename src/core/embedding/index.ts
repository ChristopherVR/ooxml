// DOM-free contracts a host application uses to embed any of the editors: which features it
// turns off, which UI regions it supplies itself and where documents are stored.
export * from './active-content';
export * from './storage';
export { hasUntrustedVbaProject } from '../opc/vba-sign';
export * from './cloud-files';
export * from './backstage';
export * from './capabilities';
export * from './customization';
export * from './proofing';
export * from './comment-read-state';
export * from './embedded-document';
export * from './host-account';
export * from './data-sources';
export * from './menu-commands';
export * from './people';
export * from './regions';
export * from './versioned-storage';
export { createStorageSession } from './storage-session';
export { createStorageMerger } from './storage-merge';
export { createLazyMerger, storageConflictOf, type SnapshotMerger } from './editor-merge';
