import { describe, expect, it } from 'vitest';
import { unzipSync, strFromU8 } from 'fflate';
import { openPdf, type PdfPageRule } from '../../pdf/index';
import { simplePdf } from '../../pdf/test-support/build';
import { convertPdf } from './import';
import { applyHighlights, pageLines } from './lines';
import { learnNoBreakSpaces, markNoBreakSpaces, spaceContext, type SpacedText } from './no-break';

const NB = String.fromCharCode(0xa0);

/** One piece per word with its trailing space, the space drawn `gaps[k]` points past its width. */
const line = (words: string[], gaps: number[], size = 10) => {
	const pieces = words.map((word, k) => ({ text: k < words.length - 1 ? `${word} ` : word, size }));
	const measured = new Map<SpacedText, Map<number, number>>();
	pieces.forEach((piece, k) => {
		if (k < gaps.length) measured.set(piece, new Map([[piece.text.length - 1, gaps[k]!]]));
	});
	const result = markNoBreakSpaces(pieces, (piece) => measured.get(piece));
	return { text: pieces.map((piece) => piece.text).join(''), ...result };
};

describe('no-break spaces from a justified line', () => {
	it('turns a space left at its width among stretched ones', () => {
		const result = line(['Total', ':', 'one', 'two', 'three'], [0, 1.5, 1.5, 1.5]);
		expect(result).toEqual({ text: `Total${NB}: one two three`, turned: 1, justified: 1 });
	});

	it('reads squeezed lines the same way', () => {
		expect(line(['a', 'b', 'c', 'd'], [-1.2, 0, -1.2]).text).toBe(`a b${NB}c d`);
	});

	it('does not read pair kerning after spaces as justification', () => {
		// Space-A kerning (about 0.055 em) on two spaces of a line set at its natural width.
		expect(line(['Send', 'it', 'to', 'Alice', 'and', 'Anna'], [0, 0, -0.55, 0, -0.55])).toEqual({
			text: 'Send it to Alice and Anna',
			turned: 0,
			justified: 0,
		});
		// A shared move large enough, but the moved spaces do not outnumber the others.
		expect(line(['a', 'b', 'c', 'd', 'e'], [1.5, 0, 1.5, 0])).toMatchObject({
			turned: 0,
			justified: 0,
		});
	});

	it('leaves a line alone without two spaces moved by one amount', () => {
		// Not justified: every space at its width.
		expect(line(['a', 'b', 'c'], [0, 0])).toMatchObject({ turned: 0, justified: 0 });
		// One gap wider (a column or a tab), the others at their width.
		expect(line(['a', 'b', 'c', 'd'], [0, 6, 0])).toMatchObject({ turned: 0, justified: 0 });
		// Moved by different amounts.
		expect(line(['a', 'b', 'c', 'd'], [0, 1, 3])).toMatchObject({ turned: 0, justified: 0 });
		// Moved both ways.
		expect(line(['a', 'b', 'c', 'd'], [0, 1, -1])).toMatchObject({ turned: 0, justified: 0 });
	});

	it('reads each stretch between tabs alone and skips unmeasured or doubled spaces', () => {
		const tabbed = [
			{ text: 'Name ', size: 10 },
			{ text: 'here\t', size: 10 },
			{ text: 'x ', size: 10 },
			{ text: 'y ', size: 10 },
			{ text: 'z  ', size: 10 },
			{ text: 'w', size: 10 },
		];
		const gaps = new Map<SpacedText, Map<number, number>>([
			[tabbed[0]!, new Map([[4, 0]])],
			[tabbed[2]!, new Map([[1, 2]])],
			[tabbed[3]!, new Map([[1, 2]])],
			[tabbed[4]!, new Map([[2, 0]])],
		]);
		expect(markNoBreakSpaces(tabbed, (piece) => gaps.get(piece))).toEqual({
			turned: 0,
			justified: 1,
		});
		expect(tabbed.map((piece) => piece.text).join('')).toBe('Name here\tx y z  w');
	});
});

describe('space contexts', () => {
	const at = (text: string) => spaceContext(text, text.indexOf('_'));
	it('names the places no-break spaces go', () => {
		expect(at('Total_: 5')).toBe('before-mark');
		expect(at('really_?')).toBe('before-mark');
		expect(at('word_\u00bb')).toBe('before-mark');
		expect(at('\u00ab_word')).toBe('after-quote');
		expect(at('1_000 units')).toBe('digits');
		expect(at('n\u00b0_5')).toBe('number-sign');
		expect(at('100_%')).toBe('unit');
		expect(at('one_two')).toBeUndefined();
		expect(at('2024_1234')).toBeUndefined();
		expect(at('12_34')).toBeUndefined();
	});
});

describe('no-break spaces learnt from the justified lines', () => {
	const make = (text: string, justified = false) => ({
		text,
		fragments: [{ text, size: 10 }],
		...(justified ? { justified: true as const } : {}),
	});

	it('extends a context the justified lines always keep to the other lines', () => {
		const lines = [
			make(`a${NB}: b c d`, true),
			make(`e${NB}; f g h`, true),
			make(`i${NB}: j k l`, true),
			make('last line : end ; 1 000'),
		];
		expect(learnNoBreakSpaces(lines)).toBe(2);
		expect(lines[3]!.text).toBe(`last line${NB}: end${NB}; 1 000`);
		expect(lines[3]!.fragments[0]!.text).toBe(lines[3]!.text);
	});

	it('keeps the line text in step with its rewritten fragments', () => {
		const stale = { ...make('x : y'), text: 'x :  y' };
		const lines = [
			make(`a${NB}: b`, true),
			make(`c${NB}: d`, true),
			make(`e${NB}: f`, true),
			stale,
		];
		expect(learnNoBreakSpaces(lines)).toBe(1);
		expect(stale.text).toBe(`x${NB}: y`);
	});

	it('learns nothing from too few or contradicted cases', () => {
		const few = [make(`a${NB}: b c d`, true), make('x : y')];
		expect(learnNoBreakSpaces(few)).toBe(0);
		const mixed = [
			make(`a${NB}: b`, true),
			make(`c${NB}: d`, true),
			make(`e${NB}: f`, true),
			make('g : h', true),
			make('x : y'),
		];
		expect(learnNoBreakSpaces(mixed)).toBe(0);
		expect(mixed[4]!.text).toBe('x : y');
	});
});

describe('no-break spaces in the line reader', () => {
	it('leaves a kerned line that is not justified alone', async () => {
		const content =
			'BT /F1 10 Tf 72 700 Td [(Send it to ) 55 (Alice and ) 55 (Anna by noon)] TJ ET';
		const page = await (await openPdf(simplePdf(content))).page(0);
		const [read] = pageLines(0, page.spans).lines;
		expect(read!.text).toBe('Send it to Alice and Anna by noon');
		expect(read!.text).not.toContain(NB);
		expect(read!.justified).toBeUndefined();
	});

	it('splits a highlight at a no-break space', () => {
		const font = {
			name: 'Arial',
			family: 'Arial',
			bold: false,
			italic: false,
			serif: false,
			monospace: false,
		};
		const text = `aaaa${NB}bbbb cccc`;
		const span = {
			text,
			x: 0,
			y: 100,
			width: 140,
			fontSize: 10,
			font,
			color: '#000000',
			angle: 0,
			rise: 0,
		};
		const { lines } = pageLines(0, [span]);
		const rule: PdfPageRule = {
			x0: 0,
			y0: 92,
			x1: 34,
			y1: 102,
			kind: 'rect',
			stroked: false,
			filled: true,
			color: '#ffff00',
			lineWidth: 0,
		};
		applyHighlights(lines, [rule]);
		const shaded = lines[0]!.fragments.filter((fragment) => fragment.shading);
		expect(shaded.map((fragment) => fragment.text)).toEqual(['aaaa']);
	});
});

describe('no-break spaces through the import', () => {
	const documentXml = (docx: Uint8Array) =>
		strFromU8(
			unzipSync(docx, { filter: (file) => file.name === 'word/document.xml' })[
				'word/document.xml'
			]!,
		);

	it('keeps the spaces of a justified line Word draws word by word, and a no-break space glyph', async () => {
		// Every space 1.5 pt wider (a TJ shift of -150 at 10 pt) except the one after "Total".
		const words = ['Total', ':', 'twelve', 'items', 'were', 'sent', 'today'];
		const shown = words.map(
			(word, k) => `(${word}${k < words.length - 1 ? ' ' : ''})${k ? -150 : 0}`,
		);
		// WinAnsi code 0xA0 is a no-break space in the font itself.
		const content = `BT /F1 10 Tf 72 700 Td [${shown.join(' ')}] TJ 0 -20 Td (100\\240units) Tj ET`;
		const { docx } = await convertPdf(simplePdf(content));
		const xml = documentXml(docx);
		expect(xml).toContain(`Total${NB}: twelve items were sent today`);
		expect(xml).toContain(`100${NB}units`);
	});
});
