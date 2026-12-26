import { describe, expect, it } from 'vitest';
import { createDocument, type TextRun } from '../model';
import { adaptDocumentModel } from './adapter';
import { equationObject } from './equation-object';
import type { LayoutParagraph } from './input';
import { createFakeMeasurer } from './measure';

const NAMESPACES =
	'xmlns:m="http://schemas.openxmlformats.org/officeDocument/2006/math" ' +
	'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"';
const zone = (...runs: string[]) => `<m:oMath ${NAMESPACES}>${runs.join('')}</m:oMath>`;
const maths = (text: string) => `<m:r><m:t>${text}</m:t></m:r>`;
const normal = (text: string, fonts = '') =>
	`<m:r><m:rPr><m:nor/></m:rPr>${fonts && `<w:rPr><w:rFonts ${fonts}/></w:rPr>`}<m:t>${text}</m:t></m:r>`;

/** The first font of each drawn text; undefined for the math font. */
function fontsOf(svg: string): Map<string, string | undefined> {
	return new Map(
		[...svg.matchAll(/<text ([^>]*)>([^<]*)</gu)].map((match) => [
			match[2]!,
			/font-family="&quot;([^&]*)&quot;/u.exec(match[1]!)?.[1],
		]),
	);
}

function drawn(omml: string, run: Partial<TextRun> = {}, theme?: { major: string; minor: string }) {
	const model = createDocument();
	if (theme)
		model.theme = {
			colors: {},
			colorMapping: {},
			fonts: { major: { latin: theme.major }, minor: { latin: theme.minor } },
		};
	model.blocks = [
		{
			type: 'paragraph',
			id: 'p',
			runs: [{ text: '', ...run, equation: { omml, display: false } }],
		},
	];
	const { sections } = adaptDocumentModel(model);
	return fontsOf((sections[0]!.blocks[0] as LayoutParagraph).runs[0]!.object!.chart!.svg!);
}

describe('the font of normal text in an equation', () => {
	it('is the one the equation inherits, while mathematics keeps the math font', () => {
		// As in the public sample tdf170171: the sign is normal text without a font of its own.
		const fonts = drawn(zone(maths('0;'), normal('+'), maths('∞')), { fontFamily: 'Arial' });
		expect(fonts.get('+')).toBe('Arial');
		expect(fonts.get('0;')).toBeUndefined();
		expect(fonts.get('∞')).toBeUndefined();
	});

	it('is the one its own run names, by the kind of character', () => {
		const fonts = drawn(
			zone(
				normal('abé', 'w:ascii="Georgia" w:hAnsi="Verdana"'),
				normal('漢', 'w:eastAsia="SimSun"'),
			),
			{ fontFamily: 'Arial' },
		);
		expect(fonts.get('ab')).toBe('Georgia');
		expect(fonts.get('é')).toBe('Verdana');
		expect(fonts.get('漢')).toBe('SimSun');
	});

	it('follows a theme reference before a named font', () => {
		const omml = zone(normal('ab', 'w:asciiTheme="majorHAnsi" w:ascii="Georgia"'));
		expect(drawn(omml, {}, { major: 'Oswald', minor: 'Lato' }).get('ab')).toBe('Oswald');
		// The same markup under another theme is drawn again, not taken from the cache.
		expect(drawn(omml, {}, { major: 'Raleway', minor: 'Lato' }).get('ab')).toBe('Raleway');
	});

	it('is the math font where the run asks for it', () => {
		const fonts = drawn(zone(normal('cm', 'w:ascii="Cambria Math"')), { fontFamily: 'Arial' });
		expect(fonts.has('cm')).toBe(true);
		expect(fonts.get('cm')).toBeUndefined();
	});

	it('ignores a font on a mathematical run', () => {
		const run = '<m:r><w:rPr><w:rFonts w:ascii="Georgia"/></w:rPr><m:t>x</m:t></m:r>';
		expect(drawn(zone(run), { fontFamily: 'Arial' }).get('x')).toBeUndefined();
	});

	it('keeps the letters of a mathematical run in the math font, also with m:nor turned off', () => {
		// Word 16.0.20625's PDF: italic letters of a run that names Georgia are Cambria Math ones, and
		// with m:nor they are Georgia. (A digit, or a letter of `m:sty="p"`, is drawn in Georgia
		// without m:nor too, which is not done here: docs/project/parity-checklist.md.)
		const mathRun =
			'<m:r><w:rPr><w:rFonts w:ascii="Georgia" w:hAnsi="Georgia"/></w:rPr><m:t>xyz</m:t></m:r>';
		const norOffRun =
			'<m:r><m:rPr><m:nor m:val="0"/></m:rPr><w:rPr><w:rFonts w:ascii="Georgia" w:hAnsi="Georgia"/></w:rPr><m:t>uvw</m:t></m:r>';
		const norRun = normal('abc', 'w:ascii="Georgia" w:hAnsi="Georgia"');
		const fonts = drawn(zone(mathRun, norOffRun, norRun), { fontFamily: 'Arial' });
		expect(fonts.get('xyz')).toBeUndefined();
		expect(fonts.get('uvw')).toBeUndefined();
		expect(fonts.get('abc')).toBe('Georgia');
	});

	it('takes its width from the measurer', () => {
		const omml = zone(normal('ab'));
		const width = (charWidthFactor: number) =>
			equationObject(omml, 20, false, undefined, {
				latin: 'Arial',
				hAnsi: 'Arial',
				eastAsia: 'Arial',
				measurer: createFakeMeasurer({ charWidthFactor }),
			})!.widthPx;
		expect(width(2) - width(1)).toBeCloseTo(40, 1);
	});

	it('cannot leave the attribute with a hostile font name', () => {
		const { svg } = equationObject(
			zone(normal('ab', 'w:ascii="x&quot; onload=&quot;alert(1)&quot;&gt;&lt;b&gt;"')),
			20,
			false,
			undefined,
			{ latin: 'Arial', hAnsi: 'Arial', eastAsia: 'Arial' },
		)!.chart!;
		expect(svg).not.toContain('<b>');
		expect(svg).not.toContain('"alert');
		expect(svg).toContain('&lt;b&gt;');
	});
});
