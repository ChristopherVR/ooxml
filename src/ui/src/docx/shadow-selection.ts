type SelectableRoot = { getSelection?: (this: ShadowRoot) => Selection | null };

/**
 * Gives shadow roots `getSelection` where the browser lacks it (Firefox, Safari), before an editor
 * view mounts. ProseMirror otherwise adds its own to the shared prototype, a closure over the first
 * editor's shadow root, which keeps that editor and its document alive for the life of the page.
 */
export function ensureShadowSelection(): void {
	if (typeof ShadowRoot === 'undefined') return;
	(ShadowRoot.prototype as SelectableRoot).getSelection ??= function () {
		return this.ownerDocument.getSelection();
	};
}
