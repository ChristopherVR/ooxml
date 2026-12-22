/**
 * Headless hooks into the viewer's own dialogs: a host changes what a dialog
 * starts with (`draft`), refuses what the user entered (`validate`) and changes
 * or takes over what is applied (`apply`), without drawing any of the dialog.
 *
 * All three are synchronous. A hook that throws never takes the editor down: a
 * failed `draft` leaves the dialog as it was, and a failed `validate` or
 * `apply` counts as a refusal, so nothing a host meant to check goes through
 * unchecked.
 *
 * @module render/customization/dialog-hooks
 */
import type { PrintSettings } from '../../export/print-document';
import type { ResolvedCustomization } from './customization-resolve';

/** The link a hyperlink dialog edits. */
export interface ViewerHyperlinkDraft {
	/**
	 * What the link leads to. `slide` and `action` (next slide, end show) have no address, and
	 * some bindings offer only `url`. A hook reads this; changing it has no effect.
	 */
	readonly kind: 'url' | 'email' | 'file' | 'slide' | 'action';
	/** The address (`mailto:` for an e-mail link). Empty removes the link. */
	url: string;
	tooltip: string;
}

/** The dialogs with hooks, and the draft each one edits. */
export interface ViewerDialogDrafts {
	hyperlink: ViewerHyperlinkDraft;
	print: PrintSettings;
}

export type ViewerHookedDialogId = keyof ViewerDialogDrafts;

export interface ViewerDialogHooks<Draft> {
	/** The dialog opens: return the fields it should start with instead. */
	draft?(draft: Readonly<Draft>): Partial<Draft> | void;
	/** The user confirms: return a message, in the user's language, to keep the dialog open. */
	validate?(draft: Readonly<Draft>): string | null | undefined | void;
	/**
	 * The draft passed `validate`: return fields to change, or `false` when the host has dealt with
	 * it. The dialog then closes and the viewer applies nothing.
	 */
	apply?(draft: Readonly<Draft>): Partial<Draft> | false | void;
}

/** Hooks by dialog (`customization.dialogHooks`). */
export type ViewerDialogHookMap = {
	[Id in ViewerHookedDialogId]?: ViewerDialogHooks<ViewerDialogDrafts[Id]>;
};

/** What a dialog does after the user confirmed it. */
export type DialogSubmission<Draft> =
	| { status: 'apply'; draft: Draft }
	/** Stay open and show `message`. */
	| { status: 'invalid'; message: string }
	/** Close; the host applied it. */
	| { status: 'handled' };

type HookReader = Pick<ResolvedCustomization, 'dialogHooks'> | undefined;

function hooksOf<Id extends ViewerHookedDialogId>(
	resolved: HookReader,
	id: Id,
): ViewerDialogHooks<ViewerDialogDrafts[Id]> | undefined {
	return resolved?.dialogHooks[id];
}

function logFailure(id: string, error: unknown): void {
	console.error(`[pptx-viewer] A ${id} dialog hook failed:`, error);
}

const isThenable = (value: unknown): boolean =>
	typeof (value as { then?: unknown } | null | undefined)?.then === 'function';

/** `patch` over `draft`; anything but a plain synchronous answer is an error. */
function merged<Draft extends object>(draft: Draft, patch: unknown): Draft {
	if (patch === undefined || patch === null) {
		return draft;
	}
	if (typeof patch !== 'object' || isThenable(patch)) {
		throw new TypeError('a dialog hook must return fields of its draft, synchronously');
	}
	return { ...draft, ...patch };
}

/** The draft a dialog opens with, after the host's `draft` hook. */
export function openDialogDraft<Id extends ViewerHookedDialogId>(
	resolved: HookReader,
	id: Id,
	draft: ViewerDialogDrafts[Id],
): ViewerDialogDrafts[Id] {
	try {
		return merged(draft, hooksOf(resolved, id)?.draft?.({ ...draft }));
	} catch (error) {
		logFailure(id, error);
		return draft;
	}
}

/** Run `validate` and `apply` over a confirmed draft. `t` labels a hook that failed. */
export function submitDialogDraft<Id extends ViewerHookedDialogId>(
	resolved: HookReader,
	id: Id,
	draft: ViewerDialogDrafts[Id],
	t: (key: string) => string,
): DialogSubmission<ViewerDialogDrafts[Id]> {
	const hooks = hooksOf(resolved, id);
	try {
		const message: unknown = hooks?.validate?.({ ...draft });
		if (typeof message === 'string' && message !== '') {
			return { status: 'invalid', message };
		}
		if (message !== undefined && message !== null && message !== '') {
			throw new TypeError('validate must return a message or nothing, synchronously');
		}
		const answer = hooks?.apply?.({ ...draft });
		return answer === false
			? { status: 'handled' }
			: { status: 'apply', draft: merged(draft, answer) };
	} catch (error) {
		logFailure(id, error);
		return { status: 'invalid', message: t('pptx.dialog.noticeTitle') };
	}
}
