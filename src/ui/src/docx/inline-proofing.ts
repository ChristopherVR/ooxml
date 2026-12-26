/**
 * Marks what a host's services find in the text while people write (`customization.proofing` with
 * `asYouType`). This part is always there and small: it knows whether there is anything to do and
 * keeps the marks in the editor's plugin state, so they are no part of the document, its undo
 * history or a shared room. What asks the services loads on first use.
 */
import type { ProofingMark } from 'ooxml-core/proofing';
import type { Node as ProseMirrorNode } from 'prosemirror-model';
import { Plugin, PluginKey } from 'prosemirror-state';
import { DecorationSet, type EditorView } from 'prosemirror-view';
import type { EditorCore } from './editor-core';
import type { ShadedRange } from './field-shading';
import type { InlineProofingSession } from './inline-proofing-session';

export interface ProofingMarks {
	set: DecorationSet;
}
export const proofingMarks = new PluginKey<ProofingMarks>('dve-proofing-marks');

/** What each decoration says of itself. */
export interface MarkSpec {
	mark: ProofingMark;
	/** The paragraph the mark was found in. Once it is another, the mark waits to be drawn again. */
	paragraph: ProseMirrorNode;
}

export class InlineProofing {
	/** The text being edited: the main text, and a header, footer or note while it is open. */
	readonly views = new Map<EditorView, 'body' | 'story'>();
	session: InlineProofingSession | undefined;
	#loading = false;
	#drawn: { set: DecorationSet; ranges: ShadedRange[] } | undefined;

	constructor(readonly core: EditorCore) {}

	/**
	 * Whether the text may go to the host's services now. The host and the user both have to want it,
	 * and Word checks nothing in a document that is marked as final or protected against edits,
	 * tracked ones aside.
	 */
	get on(): boolean {
		const { customization, proofing } = this.core.viewOptions;
		const { asYouType, spelling, grammar } = customization.proofing;
		const { protection, packageInformation } = this.core.model;
		return Boolean(
			asYouType &&
			(spelling || grammar) &&
			proofing.spellCheck &&
			this.core.canEditBody() &&
			!packageInformation?.customProperties?.includes('_MarkAsFinal') &&
			(!protection?.enforced || protection.edit === 'trackedChanges' || protection.edit === 'none'),
		);
	}

	/** Whether these marks take the place of the browser's own. Grammar alone leaves it its spelling. */
	get spells(): boolean {
		return this.on && Boolean(this.core.viewOptions.customization.proofing.spelling);
	}

	/** The option, the host's services or the protection changed. */
	sync(): void {
		if (this.on && !this.session) this.#load();
		this.session?.sync();
	}

	#load(): void {
		if (this.#loading) return;
		this.#loading = true;
		void import('./inline-proofing-session')
			.then(({ InlineProofingSession }) => {
				this.session = new InlineProofingSession(this);
				this.session.sync();
			})
			.catch((error: unknown) => this.core.host.reportError(error))
			.finally(() => (this.#loading = false));
	}

	plugin(kind: 'body' | 'story' = 'body'): Plugin<ProofingMarks> {
		return new Plugin<ProofingMarks>({
			key: proofingMarks,
			state: {
				init: () => ({ set: DecorationSet.empty }),
				apply: (tr, marks) =>
					tr.docChanged && marks.set !== DecorationSet.empty
						? { set: marks.set.map(tr.mapping, tr.doc) }
						: marks,
			},
			props: {
				decorations: (state) => proofingMarks.getState(state)?.set,
				// The browser would mark the same words again, by its own dictionary.
				attributes: (): Record<string, string> => (this.spells ? { spellcheck: 'false' } : {}),
				handleDOMEvents: {
					blur: () => void this.session?.left(),
					compositionend: () => void this.session?.composed(),
				},
			},
			view: (view) => {
				this.views.set(view, kind);
				this.sync();
				return {
					update: (_view, before) => {
						if (this.session) this.session.update(view, before);
						else this.sync();
					},
					destroy: () => {
						this.views.delete(view);
						this.session?.closed(kind);
					},
				};
			},
		});
	}

	/** The marks of the main text for Print Layout, which draws them over its pages. */
	ranges(): readonly ShadedRange[] {
		const state = this.core.view?.state;
		const set = state && proofingMarks.getState(state)?.set;
		if (!set || set === DecorationSet.empty) return [];
		if (this.#drawn?.set !== set)
			this.#drawn = {
				set,
				ranges: set.find().map(({ from, to, spec }) => ({
					from,
					to,
					className: `dve-print-${(spec as MarkSpec).mark.kind}-mark`,
				})),
			};
		return this.#drawn.ranges;
	}
}
