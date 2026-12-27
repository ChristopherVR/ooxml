// @vitest-environment jsdom
// A paste from another window waits until what came with it is read: typing goes on meanwhile.
import { TextSelection } from 'prosemirror-state';
import type { EditorView } from 'prosemirror-view';
import { expect, it } from 'vitest';
import { copyText, placeOf, sourcePackage, targetPackage } from './__fixtures__/copied-text';
import { openPackage, setUpEditors } from './__fixtures__/picture-stories';
import { COPY_ATTRIBUTE, COPY_FORMAT, copiedParts } from './copied-parts';
import { packCopy } from './copied-transfer';
import { pastedRange } from './paste-options';

setUpEditors();

let windows = 0;
async function open() {
	const from = await openPackage(await sourcePackage());
	const { view, errors } = await openPackage(await targetPackage());
	const html = copyText(from.view, 'First', ' second');
	const data = packCopy(copiedParts(html)!, from.view.state.selection.content())!;
	/** Pastes the copied text with `mark` behind it, which is its plain text too. */
	const paste = (mark = '') => {
		const formats: Record<string, string> = {
			'text/html': html
				.replace(new RegExp(`${COPY_ATTRIBUTE}="[^"]+"`), `${COPY_ATTRIBUTE}="7-7-${++windows}"`)
				.replace(/<\/p>$/, `${mark}</p>`),
			'text/plain': mark,
			[COPY_FORMAT]: data,
		};
		const clipboardData = { getData: (format: string) => formats[format] ?? '', files: [] };
		const event = new Event('paste', { bubbles: true, cancelable: true });
		view.dom.dispatchEvent(Object.assign(event, { clipboardData }));
	};
	return { view, errors, paste };
}
const select = (view: EditorView, from: number, to = from) =>
	view.dispatch(view.state.tr.setSelection(TextSelection.create(view.state.doc, from, to)));
const type = (view: EditorView, text: string) => view.dispatch(view.state.tr.insertText(text));
const lastLines = ({ state: { doc } }: EditorView) =>
	doc.textBetween(0, doc.content.size, '|').split('|').slice(3).join('|');

it('keeps what is typed behind each paste, in order', async () => {
	const { view, errors, paste } = await open();
	select(view, placeOf(view, 'Target end') + 'Target end'.length);
	paste();
	type(view, 'ab');
	paste();
	type(view, 'cd');
	await expect.poll(() => lastLines(view)).toBe('Target endFirst3 secondabFirst4 secondcd');
	type(view, '!');
	expect(lastLines(view)).toMatch(/cd!$/);
	expect(errors).toEqual([]);
});

it('leaves the caret in a paragraph that was begun meanwhile', async () => {
	const { view, paste } = await open();
	select(view, placeOf(view, 'Target end') + 'Target end'.length);
	paste();
	type(view, 'ab');
	view.dispatch(view.state.tr.split(view.state.selection.from));
	type(view, 'cd');
	await expect.poll(() => lastLines(view)).toBe('Target endFirst3 secondab|cd');
	type(view, '!');
	expect(lastLines(view)).toMatch(/\|cd!$/);
});

it('does not replace what was typed over the selection', async () => {
	const { view, paste } = await open();
	const at = placeOf(view, 'Target end');
	select(view, at, at + 'Target'.length);
	paste();
	type(view, 'Q');
	await expect.poll(() => lastLines(view)).toBe('First3 secondQ end');
});

it.each([
	['at the caret', 'Target end'.length, 'Target endFirst3 second!First4 second?'],
	['over a selection', 0, 'First3 second!First4 second?'],
])(
	'puts a paste behind one that waits %s, as text goes on after both',
	async (_name, at, lines) => {
		const { view, errors, paste } = await open();
		const start = placeOf(view, 'Target end');
		select(view, start + at, start + 'Target end'.length);
		paste('!');
		paste('?');
		await expect.poll(() => lastLines(view)).toBe(lines);
		// Paste Options are for the last of them.
		expect(pastedRange(view)?.payload.text).toBe('?');
		type(view, '.');
		expect(lastLines(view)).toBe(`${lines}.`);
		expect(errors).toEqual([]);
	},
);
