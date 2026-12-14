import JSZip from 'jszip';
import { describe, expect, it } from 'vitest';
import { loadDocx, type DocumentModel } from '../index';
import { adaptDocumentModel } from './adapter';
import { cssFontStack, wordFaceVerticalMetrics, wordOwnVerticalMetrics } from './fonts';
import type { LayoutParagraph } from './input';
import { layoutDocumentModel } from './layout';
import type { TextMeasurer } from './measure';
import { at } from './test-helpers';
import { fontOf } from './paragraph-tokens';

describe('font fidelity', () => {
	it('adds metric-compatible substitutes and a generic family', () => {
		expect(cssFontStack('Calibri')).toBe('"Calibri", "Carlito", sans-serif');
		expect(cssFontStack('Times New Roman')).toBe(
			'"Times New Roman", "Tinos", "Liberation Serif", serif',
		);
		expect(cssFontStack('Courier New')).toBe(
			'"Courier New", "Cousine", "Liberation Mono", monospace',
		);
		expect(cssFontStack('Segoe UI')).toBe('"Segoe UI", sans-serif');
		expect(cssFontStack(undefined)).toBe('"Calibri", "Carlito", sans-serif');
	});

	it('keeps a narrow Word run on one line when its local substitute is installed', async () => {
		const zip = new JSZip();
		const paragraph = (family: string) =>
			`<w:p><w:r><w:rPr><w:rFonts w:ascii="${family}" w:hAnsi="${family}"/><w:sz w:val="24"/></w:rPr><w:t>Narrow text</w:t></w:r></w:p>`;
		zip.file(
			'word/document.xml',
			`<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:body>${paragraph('Arial Narrow')}${paragraph('Arial')}<w:sectPr><w:pgSz w:w="2640" w:h="14400"/><w:pgMar w:left="720" w:right="720"/></w:sectPr></w:body></w:document>`,
		);
		const { model } = await loadDocx(await zip.generateAsync({ type: 'uint8array' }));
		// Host simulator: Arial Narrow is absent, Liberation Sans Narrow is available, and
		// regular sans-serif advances are wider. Use the same font stack as the canvas measurer.
		const measurer: TextMeasurer = {
			widthOf: (text, font) =>
				text.length *
				(cssFontStack(font.family, font.fallback).includes('"Liberation Sans Narrow"') ? 7 : 9),
			lineHeightOf: (font) => font.sizePx * 1.15,
		};
		const [page] = layoutDocumentModel(model, measurer).pages;
		const paras = page?.columns.flatMap((column) =>
			column.blocks.filter((block) => block.kind === 'paragraph'),
		);
		expect(paras?.map((block) => block.lines.length)).toEqual([1, 2]);
	});

	it('measures runs with formatting inherited from defaults, styles and the theme', () => {
		const model: DocumentModel = {
			blocks: [
				{
					type: 'paragraph',
					id: 'h',
					style: 'Heading1',
					runs: [{ text: 'Title' }, { text: 'plain', bold: true }],
				},
				{
					type: 'paragraph',
					id: 'b',
					runs: [{ text: 'secret', vanish: true } as never, { text: 'caps', caps: true } as never],
				},
			],
			page: {
				width: 816,
				height: 1056,
				marginTop: 96,
				marginRight: 96,
				marginBottom: 96,
				marginLeft: 96,
			},
			warnings: [],
			paragraphStyles: {
				docDefaults: {},
				warnings: [],
				styles: { Heading1: { id: 'Heading1', name: 'heading 1', formatting: {} } },
			},
			characterStyles: {
				docDefaults: { fontSize: 11, fontTheme: { ascii: 'minor' } },
				warnings: [],
				styles: {
					Heading1: {
						id: 'Heading1',
						type: 'paragraph',
						formatting: {
							fontSize: 16,
							bold: true,
							fontTheme: { ascii: 'major' },
							color: '#2F5496',
						},
					},
				},
			},
			theme: {
				fonts: { major: { latin: 'Calibri Light' }, minor: { latin: 'Calibri' } },
			} as never,
		};
		const heading = at(at(adaptDocumentModel(model).sections, 0).blocks as LayoutParagraph[], 0);
		const body = at(at(adaptDocumentModel(model).sections, 0).blocks as LayoutParagraph[], 1);
		expect(at(heading.runs, 0)).toMatchObject({
			text: 'Title',
			fontSizePt: 16,
			bold: true,
			fontFamily: 'Calibri Light',
			color: '#2F5496',
		});
		// Direct formatting is absolute: bold on a bold style stays bold (ECMA-376 §17.7.3).
		expect(at(heading.runs, 1).bold).toBe(true);
		expect(body.runs.map((run) => run.text)).toEqual(['', 'CAPS']);
		expect(at(body.runs, 1)).toMatchObject({ fontFamily: 'Calibri', fontSizePt: 11 });
	});
});

describe('cssFontStack for a font Word neither has nor knows', () => {
	it('measures it with the face Word draws it with, after an installed copy', () => {
		// Marianne (the French State face) listed with family auto: Word draws it with Calibri.
		expect(cssFontStack('Marianne', { familyClass: 'auto' })).toBe(
			'"Marianne", "Calibri", "Carlito", sans-serif',
		);
		// Not in the font table: Word takes Cambria.
		expect(cssFontStack('Marianne')).toContain('"Cambria", "Caladea"');
		// A font Word knows keeps its own metric clones only.
		expect(cssFontStack('Arial')).not.toContain('Calibri');
		// A missing font the document embeds is registered under its own name, so it comes first
		// and Word's default face only measures text the embedded subset cannot draw.
		expect(cssFontStack('Chivo', { familyClass: 'auto' }).startsWith('"Chivo", "Calibri"')).toBe(
			true,
		);
	});

	it('draws Linux Libertine with Cambria, whatever its font table class (R-police-auto, M-112)', () => {
		// Word 16: the entry LibreOffice saves (family auto) under this name -> Cambria; the same
		// entry under an unknown name -> Calibri.
		const auto = { familyClass: 'auto' as const, panose: '02000503000000000000' };
		expect(cssFontStack('Linux Libertine Display G', auto)).toContain('"Cambria", "Caladea"');
		expect(cssFontStack('Linux Libertine G', auto)).not.toContain('Calibri');
		expect(cssFontStack('Inconnue A', auto)).toContain('"Calibri"');
		// Its lines are Cambria's, not those of the Libertine face Word does not draw.
		expect(wordOwnVerticalMetrics('Linux Libertine Display G')).toBeUndefined();
		expect(wordFaceVerticalMetrics('Linux Libertine Display G', auto)).toStrictEqual(
			wordFaceVerticalMetrics('Cambria'),
		);
	});
	it("follows Word's alias table for plain names it maps (R-police-pv-2)", () => {
		// Word 16: "Futura" -> Century Gothic, "Palatino" -> Palatino Linotype, "Times" -> Times New Roman.
		expect(cssFontStack('Futura')).toContain('"Century Gothic"');
		expect(cssFontStack('Futura')).not.toContain('Cambria');
		expect(cssFontStack('Palatino')).toContain('"Palatino Linotype"');
		expect(cssFontStack('Times')).toContain('"Times New Roman"');
		// Lines on the Windows metrics of the face Word draws.
		expect(wordFaceVerticalMetrics('Palatino')).toStrictEqual(
			wordFaceVerticalMetrics('Palatino Linotype'),
		);
		expect(wordFaceVerticalMetrics('Times')).toStrictEqual(
			wordFaceVerticalMetrics('Times New Roman'),
		);
		expect(wordFaceVerticalMetrics('Futura')).toStrictEqual(
			wordFaceVerticalMetrics('Century Gothic'),
		);
	});
});

describe('cssFontStack for a font Word has but the browser may lack', () => {
	it('keeps the generic family for a font of the Windows and Office table', () => {
		// Office installs Arial Rounded MT Bold and Word draws it: a browser without it measures the
		// generic family, not Word's face for a missing font (a flyer set in it ran onto 2 pages).
		const stack = cssFontStack('Arial Rounded MT Bold', { familyClass: 'swiss' });
		expect(stack).not.toContain('Calibri');
		expect(stack.startsWith('"Arial Rounded MT Bold"')).toBe(true);
		// A missing font outside the table still takes Word's default face.
		expect(cssFontStack('Marianne', { familyClass: 'swiss' })).toContain('"Calibri"');
	});
});

describe('cssFontStack for right-to-left complex-script text', () => {
	it('leaves out the Latin default faces of a font Word lacks', () => {
		// An Arabic sermon in adwa-assalaf (family auto): Word's PDF draws its text in Arial, the
		// face the generic family gives it, not in Calibri, which has no Arabic.
		const fallback = { familyClass: 'auto' };
		expect(cssFontStack('adwa-assalaf', fallback)).toContain('"Calibri"');
		expect(cssFontStack('adwa-assalaf', fallback, true)).toBe('"adwa-assalaf", sans-serif');
	});

	it('marks the font of a w:rtl run as complex script', async () => {
		const W = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
		const zip = new JSZip();
		zip.file(
			'word/document.xml',
			`<w:document xmlns:w="${W}"><w:body><w:p><w:pPr><w:bidi/></w:pPr>` +
				'<w:r><w:rPr><w:rFonts w:ascii="adwa-assalaf" w:cs="adwa-assalaf"/><w:rtl/></w:rPr><w:t>نص</w:t></w:r>' +
				'<w:r><w:rPr><w:rFonts w:ascii="adwa-assalaf" w:cs="adwa-assalaf"/></w:rPr><w:t>Latin</w:t></w:r>' +
				'</w:p></w:body></w:document>',
		);
		const { model } = await loadDocx(await zip.generateAsync({ type: 'uint8array' }));
		const paragraph = adaptDocumentModel(model).sections[0]!.blocks[0] as LayoutParagraph;
		expect(paragraph.runs.map((run) => fontOf(run).complexScript)).toEqual([true, undefined]);
	});
});
