import { describe, expect, it } from 'vitest';
import { PdfCMap } from './cmap';

const parse = (text: string): PdfCMap => PdfCMap.parse(new TextEncoder().encode(text));
const FULL_BF = '<0000> <FFFF> <0041>\n';

describe('CMap range expansion', () => {
	it('expands a full range and a handful of ranges as written', () => {
		const cmap = parse(`2 beginbfrange\n${FULL_BF}<010000> <010002> <0061>\nendbfrange\n`);
		expect(cmap.unicode.get(0)).toBe('A');
		expect(cmap.unicode.get(1)).toBe('B');
		expect(cmap.unicode.get(0x010002)).toBe('c');
		const cid = parse('1 begincidrange\n<0000> <00FF> 100\nendcidrange\n');
		expect(cid.cid.get(0xff)).toBe(355);
	});

	it('stops expanding once the ranges of one CMap pass the budget', () => {
		// 1,000 full ranges would be 65 million codes; the ones past the budget are not applied.
		const early = '<0000> <FFFF> <0041>\n'.repeat(80);
		const late = '<020000> <020005> <0058>\n';
		const cmap = parse(`81 beginbfrange\n${early}${late}endbfrange\n`);
		expect(cmap.unicode.get(0x020000)).toBeUndefined();
		expect(cmap.unicode.get(0x100)).toBe('A');
	});

	it('finishes a stream of thousands of full ranges', () => {
		const text = `3000 begincidrange\n${'<0000> <FFFF> 0\n'.repeat(3000)}endcidrange\n`;
		expect(parse(text).cid.get(5)).toBe(5);
	});
});
