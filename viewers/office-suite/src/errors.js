const RETAINED_ERRORS = 5;
const DEFAULT_ERROR = 'This action did not finish. Try again.';
const RUNTIME_ERROR = 'OOXML Office ran into an unexpected error. Try the action again.';
const abort = (error) => error?.name === 'AbortError';

/** User-facing conflicts that a multi-file export can report without exposing parser errors. */
export class WorkspaceCopyError extends Error {}

/**
 * Why a presentation that stayed open after its load failed is not saved, exported or sent. The
 * error carries its name as `incomplete`: saving again cannot help, closing it can.
 */
export const incompleteRefusal = (name) =>
	Object.assign(
		new Error(
			`${name} did not finish loading, so it cannot replace the full file. Use "Save the loaded slides as a copy" in the presentation to keep your edits.`,
		),
		{ incomplete: name },
	);

/** Why a command refused while the assistant's suggestions show. */
export const previewRefusal = (name) =>
	new Error(
		`${name} is showing the assistant's suggestions. Apply or discard them in the suggestions panel first.`,
	);

/** Saving must stop if Office cannot keep the previous version. */
export class VersionHistorySaveError extends Error {
	constructor(cause) {
		super(
			'Office could not keep the previous version. Your edits are still open. Try saving again.',
			{ cause },
		);
	}
}

/** Keep action details useful without showing URLs, credentials, document markup or traces. */
export function suiteErrorMessage(error, fallback = DEFAULT_ERROR) {
	if (!(error instanceof Error)) return fallback;
	const message = error.message.trim();
	if (!message || message.length > 240 || /[\r\n<>]/u.test(message)) return fallback;
	if (/dynamically imported module|module script|unable to preload/iu.test(message))
		return 'Could not load part of the app. Check your connection, then reload the app.';
	if (
		/\b(?:authorization|bearer|password|secret|token|(?:api|access)[ -]?key)\s*[:= ]/iu.test(
			message,
		) ||
		/\b[a-z]:\\[^\s]|(?:^|\s)\/(?:Users|home|tmp|var)\//iu.test(message)
	)
		return fallback;
	return message.replace(/\b(?:https?|blob|data|file):\S+/giu, '[address]');
}

/** Local, dismissible feedback, separate from the status line and any progress updates. */
export function reportSuiteError(error, fallback, { announce = true } = {}) {
	if (abort(error)) return;
	const panel = document.getElementById('workspace-error-panel');
	const list = document.getElementById('workspace-errors');
	if (!panel || !list) return;
	const message = suiteErrorMessage(error, fallback);
	if ([...list.children].some((item) => item.textContent === message)) return;
	panel.hidden = false;
	const item = document.createElement('li');
	item.textContent = message;
	list.append(item);
	while (list.children.length > RETAINED_ERRORS) list.firstElementChild.remove();
	const announcement = document.getElementById('workspace-error-announcement');
	if (announce && announcement) announcement.textContent = message;
}

export function installSuiteErrorReporting() {
	const panel = document.getElementById('workspace-error-panel');
	const clear = document.getElementById('dismiss-workspace-errors');
	let returnFocus;
	panel?.addEventListener('focusin', (event) => {
		const previous = event.relatedTarget;
		if (previous instanceof HTMLElement && !panel.contains(previous)) returnFocus = previous;
	});
	clear?.addEventListener('click', () => {
		const restore = panel?.contains(document.activeElement);
		const previous = returnFocus;
		returnFocus = undefined;
		document.getElementById('workspace-errors')?.replaceChildren();
		document.getElementById('workspace-error-announcement')?.replaceChildren();
		if (panel) panel.hidden = true;
		if (!restore) return;
		// The old control can disappear when the workspace changes layout.
		for (const target of [
			previous,
			document.getElementById('launcher-toggle'),
			document.getElementById('chrome-toggle'),
		]) {
			if (!target?.isConnected || !target.getClientRects().length) continue;
			target.focus({ preventScroll: true });
			if (document.activeElement === target) break;
		}
	});
	// Catch failures that have no operation boundary. Keep their raw values in browser diagnostics;
	// never display a global rejection's message or a cross-origin script's payload in the suite.
	window.addEventListener('error', (event) => {
		if (!abort(event.error) && !/^ResizeObserver loop /u.test(event.message))
			reportSuiteError(undefined, RUNTIME_ERROR);
	});
	window.addEventListener('unhandledrejection', (event) => {
		if (!abort(event.reason)) reportSuiteError(undefined, RUNTIME_ERROR);
	});
}
