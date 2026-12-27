/** People who share one text box, for the tests of `shared-text/`. */
import * as Y from 'yjs';

import { listBuiltinSmartArtLayouts } from '../../../../core/utils/smartart-builtin-layouts';
import { textSmartArtData } from '../../../../core/utils/smartart-builtin-layouts/text-layout';
import type { PptxElement, PptxSlide, PptxSmartArtData } from '../../../../index';
import { reconcileSlidesInYDoc } from '../../collaboration-reconcile';
import { sharedTextsOf } from '../../collaboration-shared-texts';
import type { YDocLike, YjsFactories } from '../../collaboration-sync';
import { readSlidesFromYDoc, YDOC_SLIDES_KEY } from '../../collaboration-sync';
import { shareTexts } from '../shared-texts';

const factories = {
	createMap: () => new Y.Map(),
	createArray: () => new Y.Array(),
	createText: () => new Y.Text(),
} as unknown as YjsFactories;

const LOCAL = 'local-typing';

function deck(text: string): PptxSlide[] {
	const textSegments = text
		.split('\n')
		.flatMap((line, index) => [
			...(index > 0 ? [{ text: '\n', style: {}, isParagraphBreak: true }] : []),
			{ text: line, style: {} },
		]);
	const element = { id: 'a', type: 'text', x: 0, y: 0, width: 9, height: 9, text, textSegments };
	return [{ id: 's', elements: [element] }] as unknown as PptxSlide[];
}

export class Person {
	readonly doc = new Y.Doc();
	readonly #leave: (() => void) | undefined;
	#undo: Y.UndoManager | undefined;

	constructor(id: number, isReleased = false) {
		this.doc.clientID = id;
		// A page of a released version does not know of any of this.
		this.#leave = isReleased ? undefined : shareTexts(this.doc);
	}

	get text(): string {
		return (
			this.element as unknown as { textSegments: { text?: string; isParagraphBreak?: boolean }[] }
		).textSegments
			.map((run) => (run.isParagraphBreak ? '\n' : (run.text ?? '')))
			.join('');
	}

	/** Whether a warning says that a change of this person's was not kept. */
	get isTold(): boolean {
		return (this.slides[0]!.warnings ?? []).some(
			({ code }) => code === 'COLLABORATION_EDIT_DROPPED',
		);
	}

	get body(): Y.Text {
		const slide = this.doc.getArray(YDOC_SLIDES_KEY).get(0) as Y.Map<unknown>;
		const element = (slide.get('elements') as Y.Array<Y.Map<unknown>>).get(0);
		return element.get('textBody') as Y.Text;
	}

	get slides(): PptxSlide[] {
		return readSlidesFromYDoc(this.doc as unknown as YDocLike);
	}

	get element(): PptxElement {
		return this.slides[0]!.elements[0]!;
	}

	/** The items of the diagram the text became, each with as many dashes as it is levels down. */
	get items(): string[] {
		const { nodes } = (this.element as { smartArtData?: PptxSmartArtData }).smartArtData!;
		const depth = (parentId: string | undefined): number => {
			const parent = nodes.find(({ id }) => id === parentId);
			return parent ? depth(parent.parentId) + 1 : 0;
		};
		return nodes.map(({ text, parentId }) => `${'-'.repeat(depth(parentId))}${text}`);
	}

	/** Convert to SmartArt, with what this page has of the text. */
	convert(): void {
		const layout = listBuiltinSmartArtLayouts().find(({ title }) => title === 'Basic Block List')!;
		const paragraphs = this.text.split('\n').map((text) => ({ text, level: 0 }));
		const smartArtData = textSmartArtData(paragraphs, layout.id, 'made')!;
		this.#publish({ id: 'a', type: 'smartArt', x: 0, y: 0, width: 90, height: 90, smartArtData });
	}

	/** Change the diagram, as this page has it. */
	change(run: (data: PptxSmartArtData) => PptxSmartArtData): void {
		const { element } = this as { element: { smartArtData?: PptxSmartArtData } };
		this.#publish({ ...element, smartArtData: run(element.smartArtData!) });
	}

	#publish(element: object): void {
		const slides = [{ ...this.slides[0], elements: [element] }] as unknown as PptxSlide[];
		reconcileSlidesInYDoc(slides, this.doc as unknown as YDocLike, factories);
	}

	/** Write all of it at once, as an edit that was kept back until now is. */
	publish(text: string): void {
		reconcileSlidesInYDoc(deck(text), this.doc as unknown as YDocLike, factories);
	}

	/**
	 * Type `letters` one by one in place of the `gone` ones at `at`. After each letter of it the
	 * caller goes on, and what then comes from others moves the caret.
	 */
	*typing(at: number, letters: string, gone = 0): Generator<void, void> {
		const { body } = this;
		this.#undo ??= new Y.UndoManager(body, { trackedOrigins: new Set([LOCAL]) });
		const write = (run: () => void): void =>
			this.doc.transact(() => {
				run();
				sharedTextsOf(this.doc)?.note(true);
			}, LOCAL);
		write(() => {
			body.delete(at, gone);
			body.insert(at, letters.slice(0, 1), {});
		});
		for (const letter of letters.slice(1)) {
			const caret = Y.createRelativePositionFromTypeIndex(body, at + 1, -1);
			yield;
			at = Y.createAbsolutePositionFromRelativePosition(caret, this.doc)!.index;
			write(() => body.insert(at, letter, {}));
		}
	}

	/** The same without anything in between. */
	type(at: number, letters: string, gone = 0): void {
		for (const _letter of this.typing(at, letters, gone)) {
			// Nobody else does anything.
		}
	}

	undo(): void {
		this.#undo?.undo();
	}

	/** Type nothing more: what comes from others now is not in the way of it. */
	finish(): void {
		sharedTextsOf(this.doc)?.finish();
	}

	leave(): void {
		this.#leave?.();
	}
}

const everybody: Person[] = [];

/** Ends the sessions of all rooms, for `afterEach`. */
export function leaveAll(): void {
	everybody.splice(0).forEach((person) => person.leave());
}

/** Everybody gets what the others wrote, until nobody has anything new. */
export function meet(...people: readonly Person[]): void {
	for (let round = 0; round < 4; round++) {
		const updates = people.map(({ doc }) => Y.encodeStateAsUpdate(doc));
		for (const { doc } of people) {
			updates.forEach((update) => Y.applyUpdate(doc, update, 'remote'));
		}
	}
}

/** People who all have `text`; the ones at the places in `released` have a released version. */
export function room(text: string, count = 2, released: readonly number[] = []): Person[] {
	const people = Array.from(
		{ length: count },
		(_, index) => new Person(10 + index, released.includes(index)),
	);
	everybody.push(...people);
	people[0]!.publish(text);
	meet(...people);
	return people;
}
