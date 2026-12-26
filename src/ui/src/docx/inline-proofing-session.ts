/**
 * Checks an open Word document with the host's services while people write in it, and draws what
 * they find. Loaded once a host asks for it (`inline-proofing.ts`); what is asked, and when, is
 * decided in `ooxml-core/proofing`.
 */
import {
	createProofingChecker,
	type ProofingChecker,
	type ProofingParagraph,
} from 'ooxml-core/proofing';
import type { ProofingProviders } from 'ooxml-core/embedding';
import { closeHistory } from 'prosemirror-history';
import type { Node as ProseMirrorNode } from 'prosemirror-model';
import { TextSelection } from 'prosemirror-state';
import { Decoration, DecorationSet, type EditorView } from 'prosemirror-view';
import { findingMenu, type FindingMenu } from '../proofing/finding-menu';
import { proofingText } from '../proofing/proofing-strings';
import { emit } from './events';
import { proofingMarks, type InlineProofing, type MarkSpec } from './inline-proofing';
import { ProofingParagraphs } from './inline-proofing-text';
import { firstOnScreen } from './inline-proofing-screen';
import { replaceLetters } from './replace-letters';

/** The least time between two drawings; a long document waits longer. */
const DRAW_MS = 60;

/**
 * Where the letters of a mark are, or nothing when they are not what was marked. Tracked deletions
 * and the anchors of comments and fields can stand between them and are left alone.
 */
function piecesOf(doc: ProseMirrorNode, from: number, to: number, text: string) {
	const pieces: { from: number; to: number }[] = [];
	let found = '';
	doc.nodesBetween(from, to, (node, pos) => {
		if (!node.isText || node.marks.some(({ type }) => type.name === 'deletion')) return;
		const piece = { from: Math.max(from, pos), to: Math.min(to, pos + node.nodeSize) };
		found += node.text!.slice(piece.from - pos, piece.to - pos);
		const last = pieces.at(-1);
		if (last?.to === piece.from) last.to = piece.to;
		else pieces.push(piece);
	});
	return found === text ? pieces : [];
}

/** The parts of the host's services that marks come from. */
const ASKED = ['spelling', 'grammar', 'language'] as const;

function sameMark(a: Decoration, b: Decoration): boolean {
	const [one, other] = [a.spec as MarkSpec, b.spec as MarkSpec];
	return (
		a.from === b.from &&
		a.to === b.to &&
		one.paragraph === other.paragraph &&
		one.mark.kind === other.mark.kind &&
		one.mark.message === other.mark.message &&
		one.mark.suggestions.join('\n') === other.mark.suggestions.join('\n')
	);
}

export class InlineProofingSession {
	checker!: ProofingChecker;
	#on = false;
	#file = -1;
	#providers: ProofingProviders = {};
	/** The view where the last change was typed; the word at its caret is not finished yet. */
	#typing: EditorView | undefined;
	#paragraphs = new ProofingParagraphs();
	/** The marks of each paragraph since the last answer. */
	#known = new WeakMap<ProofingParagraph, Decoration[]>();
	#timer: ReturnType<typeof setTimeout> | undefined;
	#cost = 0;
	#canvas: HTMLElement | undefined;
	#status: HTMLElement | undefined;

	constructor(private readonly owner: InlineProofing) {}

	#start(): void {
		const { core } = this.owner;
		const { proofing } = core.viewOptions.customization;
		const sameFile = this.#file === core.fileGeneration;
		if (sameFile && ASKED.every((key) => this.#providers[key] === proofing[key])) return;
		const ignored = sameFile ? this.checker?.ignoredWords : undefined;
		this.checker?.stop();
		this.#file = core.fileGeneration;
		this.#providers = proofing;
		this.checker = createProofingChecker({
			providers: proofing,
			language: proofing.language ?? core.locale,
			paragraphs: () => this.#inOrder(),
			typing: () => {
				const view = this.#typing;
				if (!view || view.isDestroyed || !view.hasFocus()) return undefined;
				const { $from } = view.state.selection;
				return {
					paragraph: this.#read(view, $from.parent).id,
					at: $from.parentOffset,
				};
			},
			composing: () => [...this.owner.views.keys()].some((view) => view.composing),
			hidden: () => {
				const { hideSpellingErrors, hideGrammaticalErrors } = core.view?.state.doc.attrs ?? {};
				return { spelling: Boolean(hideSpellingErrors), grammar: Boolean(hideGrammaticalErrors) };
			},
			changed: () => {
				this.#known = new WeakMap();
				this.#drawSoon();
			},
		});
		for (const word of ignored ?? []) this.checker.ignoredWords.add(word);
	}

	#read(view: EditorView, node: ProseMirrorNode) {
		return this.#paragraphs.read(node, this.owner.views.get(view) ?? 'body', this.owner.core.model);
	}

	/** An open header, footer or note first, then the main text from the top of the screen on. */
	*#inOrder() {
		const views = [...this.owner.views].sort(([, a], [, b]) => b.localeCompare(a));
		for (const [view] of views) {
			const places = this.#paragraphs.places(view.state.doc);
			const first = firstOnScreen(this.owner.core, view, places);
			for (let index = 0; index < places.length; index++) {
				const place = places[(first + index) % places.length]!;
				yield this.#read(view, place[0]);
			}
		}
	}

	/** The host's services, an option, the protection or the document changed. */
	sync(): void {
		this.#on = this.owner.on;
		if (this.#on) {
			this.#start();
			this.#listen();
			this.checker.update();
		} else this.checker?.stop();
		this.#known = new WeakMap();
		this.#drawSoon();
	}

	readonly #scrolled = () => {
		if (this.owner.on) this.checker.update();
	};
	#listen(): void {
		const { canvas } = this.owner.core.shell;
		if (canvas === this.#canvas) return;
		this.#canvas?.removeEventListener('scroll', this.#scrolled);
		this.#canvas = canvas;
		canvas?.addEventListener('scroll', this.#scrolled, { passive: true });
	}

	update(view: EditorView, before: EditorView['state']): void {
		const { state } = view;
		if (this.owner.on !== this.#on) return this.sync();
		if (!this.#on) return;
		if (state.doc !== before.doc) {
			const { $from, empty } = state.selection;
			// What a co-author changed elsewhere leaves the user's own paragraph as it was.
			if ($from.parent !== before.selection.$from.parent) this.#typing = empty ? view : undefined;
			const hides = ({ attrs }: ProseMirrorNode) =>
				`${attrs.hideSpellingErrors}:${attrs.hideGrammaticalErrors}`;
			if (hides(state.doc) !== hides(before.doc)) this.#known = new WeakMap();
			this.checker.update();
			this.#drawSoon();
		} else if (this.#typing && !state.selection.eq(before.selection)) this.left();
	}

	/** The caret left the word that was typed: it can be checked now. */
	left(): void {
		if (!this.#typing) return;
		this.#typing = undefined;
		if (!this.owner.on) return;
		this.#known = new WeakMap();
		this.checker.update();
		this.#drawSoon();
	}

	/** An input method is done: what it wrote can be checked. */
	composed(): void {
		if (this.owner.on) this.checker.update();
	}

	closed(kind: 'body' | 'story'): void {
		if (kind !== 'body') return;
		this.checker?.stop();
		clearTimeout(this.#timer);
		this.#timer = undefined;
	}

	#drawSoon(): void {
		this.#timer ??= setTimeout(
			() => {
				this.#timer = undefined;
				this.#draw();
			},
			Math.max(DRAW_MS, 4 * this.#cost),
		);
	}

	#marksOf(view: EditorView, node: ProseMirrorNode, at: number, typed: boolean): Decoration[] {
		const paragraph = this.#read(view, node);
		const kept = typed ? undefined : this.#known.get(paragraph);
		if (kept && (!kept[0] || kept[0].from === at + (kept[0].spec as MarkSpec).mark.from))
			return kept;
		const drawn = this.checker
			.marks(paragraph)
			.map((mark) =>
				Decoration.inline(
					at + mark.from,
					at + mark.to,
					{ class: `dve-${mark.kind}-mark`, 'aria-invalid': mark.kind },
					{ mark, paragraph: node } satisfies MarkSpec,
				),
			);
		if (!typed) this.#known.set(paragraph, drawn);
		return drawn;
	}

	#draw(): void {
		const began = performance.now();
		const { core, views, on } = this.owner;
		let changed = false;
		for (const [view] of views) {
			// Text an input method is composing must not be redrawn under it.
			if (view.isDestroyed) continue;
			if (view.composing) {
				this.#drawSoon();
				continue;
			}
			const { doc, selection } = view.state;
			const typed = this.#typing === view ? selection.$from.parent : undefined;
			const marks = on
				? this.#paragraphs
						.places(doc)
						.flatMap(([node, at]) => this.#marksOf(view, node, at, node === typed))
				: [];
			const state = proofingMarks.getState(view.state);
			if (!state) continue;
			const old = state.set.find();
			if (old.length === marks.length && old.every((one, index) => sameMark(one, marks[index]!)))
				continue;
			// No transaction: nothing of the document changes, so nothing may save, undo or share it.
			state.set = DecorationSet.create(doc, marks);
			view.updateState(view.state);
			changed = true;
		}
		if (changed) core.shell.printEditing?.refresh();
		this.#cost = performance.now() - began;
	}

	/** The finding the selection is in. */
	#at(view: EditorView): (MarkSpec & { from: number; to: number }) | undefined {
		const { from, to, $from } = view.state.selection;
		const found = proofingMarks
			.getState(view.state)
			?.set.find(from, to)
			.find((one) => one.from <= from && to <= one.to);
		const spec = found?.spec as MarkSpec | undefined;
		if (!found || spec?.paragraph !== $from.parent) return undefined;
		return { ...spec, from: found.from, to: found.to };
	}

	/** What the context menu offers for the finding the selection is in. */
	menu(view: EditorView): FindingMenu | undefined {
		const found = this.#at(view);
		if (!found) return undefined;
		const { core } = this.owner;
		return findingMenu(found.mark, this.checker, {
			locale: core.locale,
			canEdit: view.editable,
			replace: (value) => {
				if (view.isDestroyed || !view.editable) return;
				const { doc } = view.state;
				const now = this.#at(view);
				// Marks are drawn again while the menu is open; the text has to be the same.
				if (now?.paragraph !== found.paragraph || now.mark.text !== found.mark.text) return;
				const [first, ...rest] = piecesOf(doc, now.from, now.to, found.mark.text);
				if (!first) return;
				const tr = closeHistory(view.state.tr);
				for (const { from, to } of rest.reverse()) tr.delete(from, to);
				view.dispatch(replaceLetters(tr, first.from, first.to, value));
				// A protected range refuses the edit. What is typed next is a step of its own.
				if (view.state.doc !== doc) view.dispatch(closeHistory(view.state.tr));
			},
			failed: (message) => {
				emit(core.element, 'document-warning', message);
				this.#say(message);
			},
		});
	}

	/** Selects the next finding after the selection; false, and says so, when there is none. */
	next(view: EditorView): boolean {
		const marks = (proofingMarks.getState(view.state)?.set.find() ?? []).sort(
			(a, b) => a.from - b.from,
		);
		const { to } = view.state.selection;
		const next = marks.find((mark) => mark.from >= to) ?? marks[0];
		if (!next) {
			this.#say(proofingText(this.owner.core.locale)('No more errors are marked.'));
			return false;
		}
		const { tr, doc } = view.state;
		view.dispatch(tr.setSelection(TextSelection.create(doc, next.from, next.to)).scrollIntoView());
		return true;
	}

	/** Tells a screen reader. */
	#say(message: string): void {
		const { element, shell } = this.owner.core;
		if (!this.#status?.isConnected) {
			this.#status = element.ownerDocument.createElement('div');
			this.#status.className = 'dve-proofing-status';
			this.#status.setAttribute('role', 'status');
			shell.canvas?.parentElement?.append(this.#status);
		}
		const status = this.#status;
		status.textContent = '';
		// A region that is new, or says the same again, is only read when its text comes later.
		setTimeout(() => (status.textContent = message), 100);
	}
}
