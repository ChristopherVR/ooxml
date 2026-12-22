// Where `<docx-editor>` finds its collaboration stack (`collaboration-stack.ts`). The editor never
// imports the stack itself, so a document nobody shares does not download Yjs:
// - `ooxml-ui/docx` provides it when it loads, so `startCollaboration` and
//   `startYjsCollaboration` stay synchronous for every host, as they always were;
// - `ooxml-ui/docx/editor` does not: the `collaboration` property loads it before joining, and a
//   host that calls the synchronous starts awaits `prepareDocxCollaboration()` first.
import type { DocxCollaborationStack } from './collaboration-stack';

let loaded: DocxCollaborationStack | undefined;
let loading: Promise<DocxCollaborationStack> | undefined;

/** Makes the stack available without loading it (`ooxml-ui/docx` does this when it loads). */
export function provideDocxCollaborationStack(stack: DocxCollaborationStack): void {
	loaded ??= stack;
}

/** Whether the stack is available, so a collaboration can start synchronously. */
export function docxCollaborationReady(): boolean {
	return loaded !== undefined;
}

/**
 * Notes that the user edited an equation, for the check of a shared document's equations
 * (`equationEdited`). Before the stack is loaded none is shared: what the document holds when it is
 * shared is its own.
 */
export function noteEquationEdit(before: string, after: string): void {
	loaded?.equationEdited(before, after);
}

/** The stack, for code that runs only once a collaboration started (or is starting). */
export function docxCollaborationStack(): DocxCollaborationStack {
	if (!loaded)
		throw new Error(
			'Word collaboration is not loaded: await prepareDocxCollaboration() before starting it.',
		);
	return loaded;
}

/**
 * Loads Word's collaboration code (Yjs, the ProseMirror bindings and `ooxml-core/collab`) so that
 * `startCollaboration` and `startYjsCollaboration` can run. Needed only with
 * `ooxml-ui/docx/editor`, which leaves that code out until a document is shared; `ooxml-ui/docx`
 * has it loaded already, and the `collaboration` property loads it by itself. Resolves at once
 * when it is loaded; a failed download rejects, and a later call tries again.
 */
export async function prepareDocxCollaboration(): Promise<void> {
	if (loaded) return;
	loading ??= import('./collaboration-stack').then(
		({ docxCollaborationStack: stack }) => (loaded ??= stack),
		(cause: unknown) => {
			loading = undefined;
			throw cause;
		},
	);
	await loading;
}
