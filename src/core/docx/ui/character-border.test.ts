import { describe, expect, it } from 'vitest';
import { CHARACTER_BORDER, characterBorderShown, characterBorderStyle } from './character-border';
import { runPropertiesMark } from './run-extra-mark';
import { buildXml, parseXml, WORD_NS } from '../xml';
import { writeBorderSide } from '../table-defaults';
import { borderSide } from '../table-borders';
import { eighthPoints } from '../units';

describe('the character border', () => {
	it('is the single half-point automatic line Word writes for Character Border', () => {
		const doc = parseXml(`<w:rPr xmlns:w="${WORD_NS}"><w:bdr/></w:rPr>`);
		const edge = doc.getElementsByTagNameNS(WORD_NS, 'bdr')[0]!;
		writeBorderSide(edge, CHARACTER_BORDER);
		expect(buildXml(doc)).toContain('<w:bdr w:val="single" w:sz="4" w:space="0" w:color="auto"/>');
		expect(borderSide(edge)).toEqual({ style: 'single', sizeEighthPoints: 4 });
	});

	it('is shown unless its style switches it off', () => {
		expect(characterBorderShown(CHARACTER_BORDER)).toBe(true);
		expect(characterBorderShown({ style: 'none' })).toBe(false);
		expect(characterBorderShown({ style: 'nil' })).toBe(false);
		expect(characterBorderShown(undefined)).toBe(false);
	});

	it('draws on the editing surface in its style, width, colour and spacing', () => {
		expect(characterBorderStyle(CHARACTER_BORDER)).toBe('border:0.5pt solid currentColor');
		expect(
			characterBorderStyle({
				style: 'double',
				sizeEighthPoints: eighthPoints(12),
				color: '#C00000',
				spacePoints: 2,
			}),
		).toBe('border:1.5pt double #C00000;padding:0 2pt');
		expect(characterBorderStyle({ style: 'none' })).toBe('');
		const dom = runPropertiesMark.toDOM!(
			{ attrs: { props: { textBorder: CHARACTER_BORDER } } } as never,
			true,
		) as unknown as [string, Record<string, string>];
		expect(dom[1].style).toContain('border:0.5pt solid currentColor');
	});
});
