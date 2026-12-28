import type { VisioFormattedSpan } from 'ooxml-core/visio/ui';

/** Said after the reason when typed text waits for its shape's text to be edited again. */
export const TYPED_TEXT_KEPT =
	'The text you typed is kept: edit the text of its shape again to get it back.';

interface Draft {
	text: string;
	spans: readonly VisioFormattedSpan[];
}

/** Text the drawing's size refused, by shape, for as long as the same file is open. */
export class KeptText {
	#generation = -1;
	#drafts = new Map<string, Draft>();
	#of(generation: number): Map<string, Draft> {
		if (generation !== this.#generation) this.#drafts.clear();
		this.#generation = generation;
		return this.#drafts;
	}
	keep(generation: number, pageId: string, shapeId: string, draft: Draft): void {
		this.#of(generation).set(`${pageId}\n${shapeId}`, draft);
	}
	/** The text kept for a shape, which is no longer kept. */
	take(generation: number, pageId: string, shapeId: string): Draft | undefined {
		const drafts = this.#of(generation);
		const key = `${pageId}\n${shapeId}`;
		const draft = drafts.get(key);
		drafts.delete(key);
		return draft;
	}
	clear(): void {
		this.#drafts.clear();
	}
}

/** Whether the keyboard is on the canvas or on nothing, so typing meant for elsewhere is not taken. */
export function canvasMayTakeFocus(viewport: HTMLElement): boolean {
	const doc = viewport.ownerDocument;
	let active = doc.activeElement;
	while (active?.shadowRoot?.activeElement) active = active.shadowRoot.activeElement;
	const root = viewport.getRootNode();
	return (
		!active ||
		active === doc.body ||
		active === doc.documentElement ||
		active === viewport ||
		('host' in root && active === root.host)
	);
}
