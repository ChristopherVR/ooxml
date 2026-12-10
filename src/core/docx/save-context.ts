import type { DocumentModel } from './model';
import type { PackageContext } from './parse';
import { sharedWeakMap } from './shared-state';

// Written by `loadDocx` in whichever entry loaded the package (`ooxml-core/docx/load` too), read
// by `saveDocx` in the entry that saves it. Kept apart from the writer so that loading does not
// download it: `loadDocx` imports the writer on the first save.
const contexts = sharedWeakMap<DocumentModel, PackageContext>('docx.packageContexts.v1');

/**
 * Saves of `model` patch the package `context` was read from. Saving never changes
 * `context.base` (the model as loaded), so every model saved against one package shares it.
 */
export function remember(model: DocumentModel, context: PackageContext): void {
	contexts.set(model, context);
}

/** The package `model` was loaded from, or undefined for a new document. */
export const packageContextOf = (model: DocumentModel): PackageContext | undefined =>
	contexts.get(model);
