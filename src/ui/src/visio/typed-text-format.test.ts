import { expect, it } from 'vitest';
import { TypedTextFormat } from './typed-text-format';

function setup(value: string, caret = value.length) {
	const input = { value, selectionStart: caret, selectionEnd: caret };
	const format = new TypedTextFormat(input);
	format.reset();
	const put = (next: string, at: number) => {
		Object.assign(input, { value: next, selectionStart: at, selectionEnd: at });
		format.follow();
	};
	return { input, format, put };
}

it('tells what was typed from the insertion point among equal letters', () => {
	const { format, put } = setup('aaa', 1);
	format.choose({ bold: true });
	put('aaaa', 2);
	expect(format.spans).toEqual([{ start: 1, end: 2, patch: { bold: true } }]);
	put('aaaaa', 3);
	put('aaaa', 2);
	expect(format.spans).toEqual([{ start: 1, end: 2, patch: { bold: true } }]);
	expect(format.caret).toEqual({ bold: true });
});

it('keeps surrogate pairs whole and follows a composition that replaces its own text', () => {
	const { format, put } = setup('😀', 2);
	format.choose({ italic: true });
	put('😀😁', 4);
	expect(format.spans).toEqual([{ start: 2, end: 4, patch: { italic: true } }]);
	put('😀に', 3);
	put('😀日本', 4);
	expect(format.spans).toEqual([{ start: 2, end: 4, patch: { italic: true } }]);
});

it('lets a plain colour replace a theme colour and joins equal neighbours', () => {
	const { format, put } = setup('');
	format.choose({ fontColor: '#112233', fontColorTheme: { slot: 'accent1' } as never });
	put('a', 1);
	format.choose({ fontColor: '#445566' });
	put('ab', 2);
	put('abc', 3);
	expect(format.spans).toEqual([
		{ start: 0, end: 1, patch: { fontColor: '#112233', fontColorTheme: { slot: 'accent1' } } },
		{ start: 1, end: 3, patch: { fontColor: '#445566' } },
	]);
	put('', 0);
	expect(format.waiting).toBe(false);
});

it('takes inserted text with its own formats, also where it starts like the text it replaces', () => {
	const { input, format, put } = setup('abc', 3);
	const insert = {
		start: 0,
		end: 3,
		text: 'abd\ne',
		spans: [
			{ start: 0, end: 3, patch: { bold: true } },
			{ start: 4, end: 5, patch: {}, paragraph: { bulletStyle: 1 } },
		],
	};
	format.insert(insert, () => {
		Object.assign(input, { value: 'abd\ne', selectionStart: 5, selectionEnd: 5 });
	});
	expect(format.spans).toEqual(insert.spans);
	// A line typed after it is in the list too, and one deleted whole leaves the others as they were.
	put('abd\ne\nf', 7);
	expect(format.spans.slice(1)).toEqual([
		{ start: 4, end: 5, patch: {}, paragraph: { bulletStyle: 1 } },
		{ start: 6, end: 7, patch: {}, paragraph: { bulletStyle: 1 } },
	]);
	put('e\nf', 0);
	expect(format.spans).toEqual([
		{ start: 0, end: 1, patch: {}, paragraph: { bulletStyle: 1 } },
		{ start: 2, end: 3, patch: {}, paragraph: { bulletStyle: 1 } },
	]);
	put('', 0);
	expect(format.waiting).toBe(false);
});

it('gives each of many paragraphs the format it came with', () => {
	const { format } = setup('a\n\nbc\nd');
	const spans = [
		{ start: 0, end: 1, patch: {}, paragraph: { bulletStyle: 1 } },
		{ start: 2, end: 2, patch: {}, paragraph: { bulletStyle: 2 } },
		{ start: 6, end: 7, patch: {}, paragraph: { bulletStyle: 3 } },
	];
	format.replace(spans);
	expect(format.spans).toEqual(spans);
});
