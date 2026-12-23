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
