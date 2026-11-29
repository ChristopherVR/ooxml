import { describe, expect, it } from 'vitest';
import { measureFaceAdvances, topUpAdvances, workerFonts } from './worker-fonts';
import { MAX_TOP_UP } from './text-measurer';

/** A page whose canvas draws "Host Face" at 0.6 em per character (0.66 bold), others at 0.5. */
function page(faces: unknown[]) {
	const fonts: string[] = [];
	const context = {
		font: '',
		fontKerning: 'auto',
		measureText(text: string) {
			fonts.push(context.font);
			const size = Number(/(\d+)px/.exec(context.font)![1]);
			const advance = context.font.includes('"Host Face"')
				? context.font.includes('bold')
					? 0.66
					: 0.6
				: 0.5;
			return { width: [...text].length * advance * size };
		},
	};
	const doc = {
		fonts: { has: (face: unknown) => faces.includes(face) },
		createElement: () => ({ getContext: () => context }),
	} as unknown as Document;
	return { doc, fonts };
}
const face = (family: string, status = 'loaded') =>
	({ family, status, load: () => Promise.resolve() }) as unknown as FontFace;
const edit = { type: 'replace-plain-text' as const, pageId: '0', shapeId: '1', text: 'Ωmega' };

describe('measureFaceAdvances', () => {
	it("measures each character of a loaded host FontFace in every style, and the edit's own", () => {
		const host = face('"Host Face"');
		const { doc, fonts } = page([host]);
		const tables = workerFonts([host], [edit], doc)!.advances;
		expect(tables.map(({ family, bold, italic }) => [family, bold, italic])).toEqual([
			['Host Face', false, false],
			['Host Face', false, true],
			['Host Face', true, false],
			['Host Face', true, true],
		]);
		expect(tables[0]!.widths['a']).toBeCloseTo(0.6, 9);
		expect(tables[0]!.widths['é']).toBeCloseTo(0.6, 9);
		expect(tables[0]!.widths['Ω']).toBeCloseTo(0.6, 9);
		expect(tables[2]!.widths['a']).toBeCloseTo(0.66, 9);
		// Without kerning, at the reference size, with no fallback family.
		expect(fonts).toContain('bold 2048px "Host Face"');
	});

	it('leaves out a face that has not loaded or is not in the page set', () => {
		const loading = face('Host Face', 'loading');
		const elsewhere = face('Elsewhere');
		const { doc } = page([loading]);
		expect(measureFaceAdvances([loading, elsewhere], ['a'], doc)).toEqual([]);
	});
});

describe('topUpAdvances', () => {
	it("measures the characters the worker asks for in the host's FontFace entries only", () => {
		const host = face('Host Face');
		const { doc } = page([host]);
		const tables = topUpAdvances(
			[{ family: 'Acme', data: new Uint8Array(4) }, host],
			['Ж', '\u{1F600}', 'ab', '\n', 7],
			doc,
		);
		expect(tables).toHaveLength(4);
		// One code point each: a pair is one character; longer strings and controls are left out.
		expect(Object.keys(tables[0]!.widths)).toEqual(['Ж', '\u{1F600}']);
		expect(tables[0]!.widths['\u{1F600}']).toBeCloseTo(0.6, 9);
	});

	it('measures a run of shaped letters whole, and still no other longer string', () => {
		const host = face('Host Face');
		const { doc } = page([host]);
		const salam = 'سلام سلام';
		const tables = topUpAdvances([host], [salam, 'ab', `a${salam}`], doc);
		// The page's canvas draws every character at 0.6 em here, joined or not.
		expect(Object.keys(tables[0]!.widths)).toEqual([salam]);
		expect(tables[0]!.widths[salam]).toBeCloseTo(9 * 0.6, 9);
	});

	it('refuses a request that is not a bounded list', () => {
		const host = face('Host Face');
		const { doc } = page([host]);
		expect(topUpAdvances([host], 'Ж', doc)).toEqual([]);
		expect(topUpAdvances([host], Array(MAX_TOP_UP + 1).fill('Ж'), doc)).toEqual([]);
		expect(topUpAdvances([host], ['Ж'], undefined)).toEqual([]);
	});
});

describe('workerFonts', () => {
	it('sends byte and URL entries as files and FontFace entries as advances', () => {
		const host = face('Host Face');
		const { doc } = page([host]);
		const data = new Uint8Array([0, 1, 0, 0]);
		const sent = workerFonts(
			[host, { family: 'Acme', data }, { family: 'Nope', src: 'javascript:alert(1)' }],
			[],
			doc,
		)!;
		expect(sent.files).toEqual([{ family: 'Acme', data }]);
		expect(sent.files[0]).not.toBe(data);
		expect(sent.advances).toHaveLength(4);
		expect(workerFonts([], [], doc)).toBeUndefined();
	});
});
