import { afterEach, describe, expect, it, vi } from 'vitest';
import type { VisioParagraph, VisioText, VisioTextRun } from 'ooxml-core/visio';
import { TextHistory, type TextMoment } from './formatted-text-history';
import { hasOwnFormats } from './formatted-text-look';
import { characterBeside, offsetIn, placeIn, readText } from './formatted-text-offsets';
import { forgetPaint, paintText } from './formatted-text-paint';
import { FormattedTextBox } from './viewer-formatted-text';

const run = (text: string, extra: Partial<VisioTextRun> = {}): VisioTextRun => ({
	text,
	fontFamily: 'Arial',
	fontSize: 0.125,
	color: '#000000',
	bold: false,
	italic: false,
	underline: false,
	...extra,
});
function textOf(runs: VisioTextRun[], extra: Partial<VisioParagraph>[] = []): VisioText {
	const plainText = runs.map((item) => item.text).join('');
	let start = 0;
	const paragraphs = plainText.split('\n').map((line, index): VisioParagraph => {
		const paragraph: VisioParagraph = {
			start,
			end: start + line.length,
			horizontalAlign: 'left',
			indentLeft: 0,
			indentRight: 0,
			indentFirst: 0,
			spaceBefore: 0,
			spaceAfter: 0,
			lineSpacing: { kind: 'multiple', value: 1.2 },
			direction: 'ltr',
			...extra[index],
		};
		start += line.length + 1;
		return paragraph;
	});
	return {
		plainText,
		runs,
		paragraphs,
		fontFamily: 'Arial',
		fontSize: 0.125,
		color: '#000000',
		horizontalAlign: 'left',
	} as unknown as VisioText;
}
const boxFor = (text: VisioText) => {
	const box = document.body.appendChild(document.createElement('div'));
	paintText(box, text, 100);
	return box;
};
afterEach(() => document.body.replaceChildren());

describe('formatted text of the on-shape editor', () => {
	it('paints a block for each paragraph and a span for each format', () => {
		const text = textOf([
			run('ab'),
			run('CD', { bold: true, color: '#ff0000' }),
			run('\nsecond ', { italic: true }),
			run('H', { position: 'superscript', underline: true }),
		]);
		const box = boxFor(text);
		expect(Array.from(box.children, (item) => item.children.length)).toEqual([2, 2]);
		const [, bold] = box.children[0]!.children as unknown as HTMLElement[];
		expect(bold!.style.fontWeight).toBe('bold');
		expect(bold!.style.fontSize).toBe('12.5px');
		expect(readText(box)).toBe(text.plainText);
	});

	it('maps every offset to a place and back, empty lines and bullets included', () => {
		const bullet = { text: '•', fontFamily: 'Arial', fontSize: 0.125, offset: 0 };
		const text = textOf(
			[run('\nab'), run('CD\n\n', { bold: true }), run('e😀\n')],
			[{}, { bullet, indentLeft: 0.2, indentFirst: -0.2 }],
		);
		const box = boxFor(text);
		expect(readText(box)).toBe(text.plainText);
		for (let at = 0; at <= text.plainText.length; at++)
			expect(offsetIn(box, placeIn(box, at)), String(at)).toBe(at);
		expect(offsetIn(box, { node: box, offset: 1 })).toBe(1);
		expect(offsetIn(box, { node: box, offset: box.childNodes.length })).toBe(text.plainText.length);
		expect(offsetIn(box, { node: document.body, offset: 0 })).toBeUndefined();
	});

	it('keeps the elements of the paragraphs that stay the same', () => {
		const lines = Array.from({ length: 50 }, (_, index) => `line ${index}`);
		const paint = (value: string[]) => textOf([run(value.join('\n')), run('!', { bold: true })]);
		const box = boxFor(paint(lines));
		const before = Array.from(box.children);
		lines[20] += 'x';
		paintText(box, paint(lines), 100);
		expect(before.filter((item) => !item.isConnected)).toEqual([before[20]]);
		lines.splice(30, 0, 'new');
		paintText(box, paint(lines), 100);
		expect(before.filter((item) => !item.isConnected)).toEqual([before[20]]);
		expect(readText(box)).toBe(`${lines.join('\n')}!`);
		// The browser changed a paragraph under an input method: all of them are painted again.
		forgetPaint(box);
		paintText(box, paint(lines), 100);
		expect(before.some((item) => item.isConnected)).toBe(false);
	});

	it('leaves text of one format to the plain field', () => {
		expect(hasOwnFormats(textOf([run('ab'), run('cd\nef')]))).toBe(false);
		expect(hasOwnFormats(textOf([run('ab'), run('', { bold: true })]))).toBe(false);
		expect(hasOwnFormats(textOf([run('ab'), run('c', { bold: true })]))).toBe(true);
		expect(hasOwnFormats(textOf([run('a\nb')], [{}, { horizontalAlign: 'right' }]))).toBe(true);
		expect(hasOwnFormats(textOf([run('a')], [{ indentLeft: 0.5 }]))).toBe(true);
	});

	it('leaves a text with too many formats to the plain field', () => {
		const runs = Array.from({ length: 10_001 }, (_, index) => run('x', { bold: index % 2 > 0 }));
		expect(hasOwnFormats(textOf(runs))).toBe(false);
		expect(hasOwnFormats(textOf(runs.slice(1)))).toBe(true);
	});

	it('shows what a command does to the field behind it, and undoes it', () => {
		const source = document.body.appendChild(document.createElement('textarea'));
		source.setAttribute('aria-label', 'Shape text');
		source.value = 'abCD';
		source.setSelectionRange(2, 2);
		const host = {
			source,
			spans: () => [],
			restored: vi.fn<() => void>(),
			key: vi.fn<(event: KeyboardEvent) => void>(),
			clipboard: vi.fn<(event: ClipboardEvent) => void>(),
			selected: vi.fn<() => void>(),
		};
		const show = () =>
			view.show(
				textOf([run(source.value.slice(0, 2)), run(source.value.slice(2), { bold: true })]),
				100,
			);
		// The editor paints first, then the box takes note of the change.
		source.addEventListener('input', () => show());
		const view = new FormattedTextBox(host);
		show();
		view.open(document.body, true);
		expect(view.box.getAttribute('aria-label')).toBe('Shape text');
		expect(source.getAttribute('aria-hidden')).toBe('true');
		source.setRangeText('©', 2, 2, 'end');
		source.dispatchEvent(new Event('input'));
		expect(readText(view.box)).toBe('ab©CD');
		const press = (init: KeyboardEventInit) =>
			view.box.dispatchEvent(new KeyboardEvent('keydown', { bubbles: true, ...init }));
		press({ key: 'z', ctrlKey: true });
		expect(source.value).toBe('abCD');
		expect(host.restored).toHaveBeenCalledTimes(1);
		press({ key: 'y', ctrlKey: true });
		expect(source.value).toBe('ab©CD');
		press({ key: 'Escape' });
		expect(host.key).toHaveBeenCalledTimes(1);
		const copy = new Event('copy', { bubbles: true, cancelable: true });
		view.box.dispatchEvent(copy);
		expect([host.clipboard.mock.calls.length, copy.defaultPrevented]).toEqual([1, true]);
		view.close();
		expect(view.box.isConnected).toBe(false);
		expect(source.hasAttribute('aria-hidden')).toBe(false);
	});

	it('gives wider and narrower letters the room they take in the drawing', () => {
		const narrow = run('two words', { fontScale: 0.5, letterSpacing: 0.01 });
		expect(hasOwnFormats(textOf([narrow]))).toBe(true);
		const box = boxFor(textOf([narrow, run(' plain')]));
		const [scaled, plain] = box.children[0]!.children as unknown as HTMLElement[];
		const words = Array.from(scaled!.children) as HTMLElement[];
		expect(words.map((word) => word.textContent)).toEqual(['two', 'words']);
		expect(words[0]!.style.transform).toBe('scale(0.5,1)');
		expect(words[0]!.style.letterSpacing).toBe('2px');
		expect(Number.parseFloat(words[0]!.style.marginInline)).toBeLessThan(0);
		expect(plain!.children).toHaveLength(0);
		expect(readText(box)).toBe('two words plain');
		expect(placeIn(box, 5)).toEqual({ node: words[1]!.firstChild, offset: 1 });
		const vertical = boxFor({ ...textOf([narrow]), vertical: true });
		expect(vertical.querySelector<HTMLElement>('span span')!.style.transform).toBe('scale(1,0.5)');
		// Words that run from the right would change places.
		const hebrew = boxFor(textOf([run('\u05d0 \u05d1', { fontScale: 0.5 })]));
		expect(hebrew.querySelector('span span')).toBeNull();
		// The limit is for the whole text, however many paragraphs it has.
		const long = run(`${'\u4e00'.repeat(7000)}\n`.repeat(3), { fontScale: 0.5 });
		expect(boxFor(textOf([long])).querySelector('span span')).toBeNull();
	});

	it('takes a letter with its marks, or an emoji, with one key', () => {
		// "e" with an accent of its own, a family of one glyph, a flag, and an astral letter.
		const text = 'ae\u0301\u{1f468}\u200d\u{1f469}\u{1f1fa}\u{1f1f3}\u{10400}';
		const before = (at: number) => characterBeside(text, at, false);
		const after = (at: number) => characterBeside(text, at, true);
		expect([after(0), after(1), after(3), after(8), after(12), after(14)]).toEqual([
			1, 2, 5, 4, 2, 0,
		]);
		// Backspace takes the accent first, as in a plain field.
		expect([before(0), before(1), before(3), before(8), before(12), before(14)]).toEqual([
			0, 1, 1, 5, 4, 2,
		]);
	});

	it('undoes typed words one at a time and takes them back', () => {
		const history = new TextHistory();
		let now: TextMoment = { value: '', start: 0, end: 0, spans: [] };
		const type = (letters: string) => {
			for (const letter of letters) {
				const value = now.value + letter;
				const next = { value, start: value.length, end: value.length, spans: [] };
				history.add(now, next, 'type');
				now = next;
			}
		};
		type('two words');
		const step = (moment: TextMoment | undefined) => (now = moment ?? now).value;
		expect(step(history.undo(now))).toBe('two ');
		expect(step(history.undo(now))).toBe('');
		expect(history.undo(now)).toBeUndefined();
		expect(step(history.redo(now))).toBe('two ');
		type('x');
		expect(history.redo(now)).toBeUndefined();
		expect(step(history.undo(now))).toBe('two ');
	});
});
