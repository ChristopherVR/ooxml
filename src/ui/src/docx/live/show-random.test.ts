// @vitest-environment jsdom
// Random edits by the user and by others, each on the document as it is then. Every word is unique,
// so it can be told whose words are there after undo and redo.
import { afterEach, describe, expect, it } from 'vitest';
import type { Block, DocumentModel, Paragraph } from 'ooxml-core/docx';
import { loadDocument } from 'ooxml-core/docx/load';
import { registerDocxEditor } from '../index';
import {
	changedBySomebody,
	coreOf,
	fileOf,
	openEditor,
	show,
	textsOf,
	viewOf,
} from './test-editor';

registerDocxEditor();
afterEach(() => document.body.replaceChildren());

function generator(seed: number) {
	let state = seed;
	const next = (max: number) => (state = (state * 48_271) % 2_147_483_647) % max;
	for (let i = 0; i < 5; i++) next(2);
	return next;
}

const wordsIn = (texts: string[]) => texts.join(' ').match(/(mine|other)\d+x/g) ?? [];

/** A place in `text` that is in no word. */
function gap(text: string, random: (max: number) => number): number {
	const places = [0, text.length];
	for (let at = 0; at < text.length; at++) if (text[at] === ' ') places.push(at, at + 1);
	return places[random(places.length)]!;
}

/** What somebody else does: words, paragraphs, formatting. */
function editByOthers(model: DocumentModel, random: (max: number) => number, word: () => string) {
	const flat = () => model.blocks.filter((item): item is Paragraph => item.type === 'paragraph');
	for (let count = 1 + random(3); count > 0; count--) {
		const list = flat();
		const target = list[random(list.length)]!;
		const run = target.runs[random(Math.max(1, target.runs.length))];
		const what = random(6);
		if (what === 0) {
			const added: Block = { type: 'paragraph', id: word(), runs: [{ text: word() }] };
			model.blocks.splice(random(model.blocks.length + 1), 0, added);
		} else if (what === 1 && run) run.bold = !run.bold;
		else if (what === 2) target.align = target.align === 'center' ? 'right' : 'center';
		else if (run) {
			const at = gap(run.text, random);
			run.text = `${run.text.slice(0, at)} ${word()} ${run.text.slice(at)}`;
		} else target.runs.push({ text: word() });
	}
}

describe('random changes by two people', () => {
	it.each([2024, 5150, 41538, 6065, 2654])(
		'keep to whoever made them (seed %i)',
		async (seed) => {
			const random = generator(seed);
			let serial = 0;
			const editor = await openEditor(
				await fileOf('Alpha beta', 'Gamma delta', 'Epsilon', 'Zeta eta'),
			);
			const view = viewOf(editor);
			const texts = () => textsOf(coreOf(editor).model);
			const others = new Set<string>();
			const mine = new Set<string>();
			const place = () => {
				const at = random(view.state.doc.childCount);
				const start = view.state.doc.child(at);
				let pos = 1;
				for (let i = 0; i < at; i++) pos += view.state.doc.child(i).nodeSize;
				return { pos, size: start.content.size, node: start };
			};
			for (let round = 0; round < 10; round++) {
				for (let count = random(3); count > 0; count--) {
					const { pos, size, node } = place();
					const at = pos + gap(node.textBetween(0, size, '', '_'), random);
					const what = random(5);
					const { tr } = view.state;
					if (what === 0) tr.split(at);
					else if (what === 1 && size)
						tr.addMark(pos, pos + size, view.state.schema.marks.bold!.create());
					else {
						const added = `mine${++serial}x`;
						mine.add(added);
						tr.insertText(` ${added} `, at);
					}
					view.dispatch(tr);
				}
				const stored = await changedBySomebody(await editor.saveBytes(), (model) =>
					editByOthers(model, random, () => {
						const added = `other${++serial}x`;
						others.add(added);
						return added;
					}),
				);
				const theirs = textsOf((await loadDocument(stored)).model);
				await show(editor, stored);
				expect(texts()).toEqual(theirs);
				expect(await editor.saveBytes()).toEqual(stored);
			}
			const full = wordsIn(texts());
			const stay = full.filter((word) => others.has(word)).sort();
			for (let n = 0; editor.undo(); n++) if (n > 200) throw new Error('endless undo');
			const undone = wordsIn(texts());
			expect(undone.filter((word) => mine.has(word))).toEqual([]);
			expect([...undone].sort()).toEqual(stay);
			expect(textsOf((await loadDocument(await editor.saveBytes())).model)).toEqual(texts());
			for (let n = 0; editor.redo(); n++) if (n > 200) throw new Error('endless redo');
			expect(wordsIn(texts()).sort()).toEqual([...full].sort());
			expect(textsOf((await loadDocument(await editor.saveBytes())).model)).toEqual(texts());
			for (let n = 0; editor.undo(); n++) if (n > 200) throw new Error('endless undo');
			expect(wordsIn(texts()).sort()).toEqual(stay);
		},
		60_000,
	);
});
