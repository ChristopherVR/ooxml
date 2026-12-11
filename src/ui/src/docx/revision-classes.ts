/**
 * The classes Draft view puts on tracked insertions, deletions and moves (`review-display.ts`,
 * `review-schema.ts`), shared by Print Layout so a host styles both views with the same selectors.
 */
export const REVISION_CLASSES: Readonly<Record<string, string>> = {
	insert: 'dve-revision-insert',
	delete: 'dve-revision-delete',
	moveTo: 'dve-revision-move dve-revision-insert',
	moveFrom: 'dve-revision-move dve-revision-delete',
};

/** Adds the Draft view classes of a tracked change of kind `kind` to `element`. */
export function addRevisionClasses(element: Element, kind: string): void {
	const classes = REVISION_CLASSES[kind];
	if (classes) element.classList.add(...classes.split(' '));
}
