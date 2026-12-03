import { describe, expect, it } from 'vitest';
import {
	eighthPoints,
	parseParagraphStyleCatalog,
	resolveParagraphFormatting,
	twips,
	type DocumentModel,
	type Paragraph,
} from '../index';
import { parseShapeElement } from '../shape-parse';
import { shapeAppearance, shapeSvg } from '../shape-svg';
import { shapeElement } from '../write-group-shape';
import { parseXml } from '../xml';
import { parseThemeFormatScheme } from '../../drawingml/format-scheme';
import { adaptDocumentModel, createFakeMeasurer, layoutSections } from './index';
import { groupParagraphBorders } from './adapt-paragraph-box';
import type { LayoutParagraph } from './input';

const measurer = createFakeMeasurer();

function minimalModel(
	blocks: DocumentModel['blocks'],
	extra: Partial<DocumentModel> = {},
): DocumentModel {
	return {
		page: {
			width: 600,
			height: 800,
			marginTop: 72,
			marginRight: 72,
			marginBottom: 72,
			marginLeft: 72,
		},
		blocks,
		warnings: [],
		...extra,
	};
}

describe('paragraph, style, border, vanish, TOC, and shape fixes (#581-#585, #588, #601)', () => {
	it('#581: direct or derived w:firstLine cancels inherited w:hanging from style', () => {
		const catalog = parseParagraphStyleCatalog(
			`<w:styles xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
				<w:style w:type="paragraph" w:styleId="HangingStyle">
					<w:pPr><w:ind w:left="284" w:hanging="284"/></w:pPr>
				</w:style>
				<w:style w:type="paragraph" w:styleId="ChildFirstLine">
					<w:basedOn w:val="HangingStyle"/>
					<w:pPr><w:ind w:firstLine="0"/></w:pPr>
				</w:style>
			</w:styles>`,
		);

		const directZero = resolveParagraphFormatting(
			{
				type: 'paragraph',
				id: 'p1',
				style: 'HangingStyle',
				indentLeftTwips: twips(0),
				firstLineTwips: twips(0),
				runs: [],
			},
			catalog,
		);
		expect(directZero.hangingTwips).toBeUndefined();
		expect(directZero.firstLineTwips).toBe(0);

		const direct360 = resolveParagraphFormatting(
			{ type: 'paragraph', id: 'p2', style: 'HangingStyle', firstLineTwips: twips(360), runs: [] },
			catalog,
		);
		expect(direct360.hangingTwips).toBeUndefined();
		expect(direct360.firstLineTwips).toBe(360);

		const derived = resolveParagraphFormatting(
			{ type: 'paragraph', id: 'p3', style: 'ChildFirstLine', runs: [] },
			catalog,
		);
		expect(derived.hangingTwips).toBeUndefined();
		expect(derived.firstLineTwips).toBe(0);
	});

	it('#582: direct w:pBdr merges side by side with inherited style borders', () => {
		const catalog = parseParagraphStyleCatalog(
			`<w:styles xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
				<w:style w:type="paragraph" w:styleId="BoxHeading">
					<w:pPr><w:pBdr>
						<w:top w:val="single" w:sz="4" w:space="4" w:color="auto"/>
						<w:left w:val="single" w:sz="4" w:space="4" w:color="auto"/>
						<w:bottom w:val="single" w:sz="4" w:space="4" w:color="auto"/>
						<w:right w:val="single" w:sz="4" w:space="4" w:color="auto"/>
					</w:pBdr></w:pPr>
				</w:style>
			</w:styles>`,
		);

		const resolved = resolveParagraphFormatting(
			{
				type: 'paragraph',
				id: 'p1',
				style: 'BoxHeading',
				borders: {
					bottom: {
						style: 'single',
						sizeEighthPoints: eighthPoints(18),
						spacePoints: 4,
						color: 'auto',
					},
				},
				runs: [],
			},
			catalog,
		);
		expect(resolved.borders?.top?.sizeEighthPoints).toBe(4);
		expect(resolved.borders?.left?.sizeEighthPoints).toBe(4);
		expect(resolved.borders?.right?.sizeEighthPoints).toBe(4);
		expect(resolved.borders?.bottom?.sizeEighthPoints).toBe(18);
	});

	it('#583: extends left/right border frames across paragraph spacing in a border group', () => {
		const border = { widthPx: 1, style: 'solid' as const, color: '#000000', spacePx: 4 };
		const p1: LayoutParagraph = {
			kind: 'paragraph',
			id: 'p1',
			spacingAfterTwips: twips(120),
			borders: { top: border, bottom: border, left: border, right: border },
			runs: [{ text: 'Line one', fontSizePt: 12 }],
		};
		const p2: LayoutParagraph = {
			kind: 'paragraph',
			id: 'p2',
			spacingBeforeTwips: twips(120),
			borders: { top: border, bottom: border, left: border, right: border },
			runs: [{ text: 'Line two', fontSizePt: 12 }],
		};
		const blocks = [p1, p2];
		groupParagraphBorders(blocks, new Map());
		const result = layoutSections(
			{
				sections: [
					{
						page: {
							widthPx: 500,
							heightPx: 500,
							marginTopPx: 50,
							marginBottomPx: 50,
							marginLeftPx: 50,
							marginRightPx: 50,
						},
						blocks,
					},
				],
			},
			measurer,
		);
		const placed = result.pages[0]!.columns[0]!.blocks;
		const b1 = placed[0]!;
		const b2 = placed[1]!;
		expect(b1.kind).toBe('paragraph');
		expect(b2.kind).toBe('paragraph');
		if (b1.kind === 'paragraph' && b2.kind === 'paragraph') {
			const b1Top = b1.yPx + (b1.frame?.topPx ?? 0);
			const b1Bottom = b1Top + (b1.frame?.heightPx ?? b1.heightPx);
			const b2Top = b2.yPx + (b2.frame?.topPx ?? 0);
			expect(b1Bottom).toBeCloseTo(b2Top, 4);
		}
	});

	it('#584: does not group bordered paragraphs when left or right indents differ', () => {
		const border = { widthPx: 1, style: 'solid' as const, color: '#000000', spacePx: 4 };
		const p1: LayoutParagraph = {
			kind: 'paragraph',
			id: 'p1',
			indentLeftTwips: twips(1134),
			indentRightTwips: twips(1134),
			borders: { top: border, bottom: border, left: border, right: border },
			runs: [{ text: 'A', fontSizePt: 12 }],
		};
		const p2: LayoutParagraph = {
			kind: 'paragraph',
			id: 'p2',
			indentLeftTwips: twips(1134),
			indentRightTwips: twips(1701),
			borders: { top: border, bottom: border, left: border, right: border },
			runs: [{ text: 'B', fontSizePt: 12 }],
		};
		const blocks = [p1, p2];
		groupParagraphBorders(blocks, new Map());
		expect((blocks[0] as LayoutParagraph).borders?.bottom).toBeDefined();
		expect((blocks[1] as LayoutParagraph).borders?.top).toBeDefined();
	});

	it('#585: resolves wps:style fillRef color through theme format scheme', () => {
		const wsp = parseXml(
			`<wps:wsp xmlns:wps="http://schemas.microsoft.com/office/word/2010/wordprocessingShape" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">
				<wps:spPr><a:prstGeom prst="rect"/></wps:spPr>
				<wps:style><a:fillRef idx="1"><a:schemeClr val="lt1"/></a:fillRef></wps:style>
			</wps:wsp>`,
		).documentElement;
		const spec = parseShapeElement(wsp);
		expect(spec?.fillRef?.index).toBe(1);
		const fmtScheme = parseThemeFormatScheme(
			parseXml(
				`<a:fmtScheme xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">
					<a:fillStyleLst><a:solidFill><a:schemeClr val="phClr"/></a:solidFill></a:fillStyleLst>
				</a:fmtScheme>`,
			).documentElement,
		);
		const look = shapeAppearance(spec!, {
			colors: { lt1: '#FFFFFF', dk1: '#000000', accent1: '#156082' },
			colorMapping: {},
			fonts: { major: { latin: 'Calibri' }, minor: { latin: 'Calibri' } },
			...(fmtScheme ? { formatScheme: fmtScheme } : {}),
		});
		expect(look.fill.toUpperCase()).toBe('#FFFFFF');
	});

	it('draws the outline from lnRef with direct properties taking precedence', () => {
		const wsp = parseXml(
			`<wps:wsp xmlns:wps="http://schemas.microsoft.com/office/word/2010/wordprocessingShape" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">
				<wps:spPr><a:prstGeom prst="line"/><a:ln><a:solidFill><a:srgbClr val="E7E6E6"/></a:solidFill></a:ln></wps:spPr>
				<wps:style><a:lnRef idx="1"><a:schemeClr val="accent1"/></a:lnRef></wps:style>
			</wps:wsp>`,
		);
		const spec = parseShapeElement(wsp.documentElement)!;
		const formatScheme = parseThemeFormatScheme(
			parseXml(
				`<a:fmtScheme xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">
					<a:lnStyleLst><a:ln w="9525" cap="rnd"><a:solidFill><a:schemeClr val="phClr"/></a:solidFill><a:round/></a:ln></a:lnStyleLst>
				</a:fmtScheme>`,
			).documentElement,
		)!;
		const theme = {
			colors: { accent1: '#4A7EBD' },
			colorMapping: {},
			fonts: { major: { latin: 'Calibri' }, minor: { latin: 'Calibri' } },
			formatScheme,
		};
		const svg = shapeSvg(spec, 100, 0, theme)!;
		expect(svg).toContain('stroke="#E7E6E6"');
		expect(svg).toContain('stroke-width="1"');
		expect(svg).toContain('stroke-linecap="round"');
		expect(svg).toContain('stroke-linejoin="round"');
		const rewritten = parseShapeElement(shapeElement(wsp, { widthPx: 100, heightPx: 0 }, spec))!;
		expect(shapeAppearance(rewritten, theme)).toEqual(shapeAppearance(spec, theme));
	});

	it.each([
		['', 2, '#4BACC6', 'bevel'],
		['<a:ln w="50800"/>', 4, '#4BACC6', 'bevel'],
		['<a:ln><a:solidFill><a:srgbClr val="AA0055"/></a:solidFill></a:ln>', 2, '#AA0055', 'bevel'],
		['<a:ln><a:noFill/></a:ln>', 2, 'none', 'bevel'],
		['<a:ln><a:miter/></a:ln>', 2, '#4BACC6', 'miter'],
	])('inherits the themed outline with direct properties %s', (direct, widthPt, color, join) => {
		const wsp = parseXml(
			`<wps:wsp xmlns:wps="http://schemas.microsoft.com/office/word/2010/wordprocessingShape" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">
				<wps:spPr><a:prstGeom prst="rect"/>${direct}</wps:spPr>
				<wps:style><a:lnRef idx="2"><a:schemeClr val="accent5"/></a:lnRef></wps:style>
			</wps:wsp>`,
		).documentElement;
		const formatScheme = parseThemeFormatScheme(
			parseXml(`<a:fmtScheme xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">
				<a:lnStyleLst><a:ln w="9525"/><a:ln w="25400"><a:solidFill><a:schemeClr val="phClr"/></a:solidFill><a:bevel/></a:ln></a:lnStyleLst>
			</a:fmtScheme>`).documentElement,
		)!;
		const appearance = shapeAppearance(parseShapeElement(wsp)!, {
			colors: { accent5: '#4BACC6' },
			colorMapping: {},
			fonts: { major: {}, minor: {} },
			formatScheme,
		});
		expect(appearance.strokeWidthPx * 0.75).toBeCloseTo(widthPt, 8);
		expect(appearance.stroke.toLowerCase()).toBe(color.toLowerCase());
		expect(appearance.strokeJoin).toBe(join);
	});

	it('#588: joins paragraphs with hidden paragraph mark (w:pPr/w:rPr/w:vanish) and drops empty ones', () => {
		const pHidden: Paragraph = {
			type: 'paragraph',
			id: 'p1',
			align: 'right',
			spacingAfterTwips: twips(240),
			sourceParagraphPropertiesXml:
				'<w:pPr xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:rPr><w:vanish/><w:specVanish/></w:rPr></w:pPr>',
			runs: [{ text: 'Lorem ipsum' }],
		};
		const pNext: Paragraph = {
			type: 'paragraph',
			id: 'p2',
			align: 'center',
			spacingBeforeTwips: twips(240),
			spacingAfterTwips: twips(0),
			runs: [{ text: 'dolor sit amet.', bold: true }],
		};
		const pEmptyHidden: Paragraph = {
			type: 'paragraph',
			id: 'p3',
			sourceParagraphPropertiesXml:
				'<w:pPr xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:rPr><w:vanish/></w:rPr></w:pPr>',
			runs: [],
		};
		const pAfter: Paragraph = {
			type: 'paragraph',
			id: 'p4',
			runs: [{ text: 'After' }],
		};
		const adapted = adaptDocumentModel(minimalModel([pHidden, pNext, pEmptyHidden, pAfter]));
		const blocks = adapted.sections[0]!.blocks;
		expect(blocks).toHaveLength(2);
		const first = blocks[0] as LayoutParagraph;
		expect(first.align).toBe('right');
		expect(first.spacingAfterTwips).toBe(0);
		expect(first.runs.map((r) => r.text).join('')).toBe('Lorem ipsumdolor sit amet.');
		expect(first.runs.some((r) => r.text.includes('dolor') && r.bold)).toBe(true);
		expect((blocks[1] as LayoutParagraph).id).toBe('p4');
	});

	it.each([false, true])(
		'keeps a hidden paragraph border when the next paragraph is shaded (%s)',
		(shaded) => {
			const model = minimalModel([
				{
					type: 'paragraph',
					id: 'hidden',
					sourceParagraphPropertiesXml:
						'<w:pPr xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:rPr><w:vanish/></w:rPr></w:pPr>',
					borders: { top: { style: 'single', sizeEighthPoints: eighthPoints(6), spacePoints: 1 } },
					runs: [{ text: 'Hidden', vanish: true }],
				},
				{
					type: 'paragraph',
					id: 'visible',
					...(shaded ? { shadingFill: '#FFDDDD' } : {}),
					runs: [{ text: 'Visible' }],
				},
			]);
			const result = layoutSections(adaptDocumentModel(model), measurer);
			const blocks = result.pages[0]?.columns[0]?.blocks;
			expect(blocks?.map(({ blockId }) => blockId)).toEqual(['visible']);
			const block = blocks?.[0];
			const frame = block?.kind === 'paragraph' ? block.frame : undefined;
			expect(frame?.borders?.top?.widthPx).toBe(shaded ? 1 : undefined);
		},
	);

	it('#601: drops built-in Hyperlink character style inside TOC field w:hyperlink results', () => {
		const model = minimalModel(
			[
				{
					type: 'paragraph',
					id: 'toc1',
					runs: [
						{ text: '', fieldChar: 'begin' },
						{ text: '', fieldCode: ' TOC \\o "1-3" \\h ' },
						{ text: '', fieldChar: 'separate' },
						{
							text: 'Heading 1',
							style: 'Hyperlink',
							link: { anchor: '_Toc1' },
							field: { instr: ' TOC \\o "1-3" \\h ' },
						},
						{ text: 'Outside Link', style: 'Hyperlink', field: { instr: ' TOC \\o "1-3" \\h ' } },
						{ text: '', fieldChar: 'end' },
					],
				},
				{
					type: 'paragraph',
					id: 'plain',
					runs: [{ text: 'Real Link', style: 'Hyperlink', link: { href: 'https://example.com' } }],
				},
			],
			{
				characterStyles: {
					docDefaults: { fontSize: 12, color: '#000000' },
					styles: {
						Hyperlink: {
							id: 'Hyperlink',
							type: 'character',
							name: 'Hyperlink',
							formatting: { color: '#0000FF', underline: true },
						},
					},
					warnings: [],
				},
			},
		);
		const adapted = adaptDocumentModel(model);
		const tocRuns = (adapted.sections[0]!.blocks[0] as LayoutParagraph).runs;
		const headingRun = tocRuns.find((r) => r.text === 'Heading 1');
		const outsideRun = tocRuns.find((r) => r.text === 'Outside Link');
		const plainRun = (adapted.sections[0]!.blocks[1] as LayoutParagraph).runs.find(
			(r) => r.text === 'Real Link',
		);
		expect(headingRun?.color).not.toBe('#0000FF');
		expect(headingRun?.underline).toBeFalsy();
		expect(outsideRun?.color).toBe('#0000FF');
		expect(outsideRun?.underline).toBeTruthy();
		expect(plainRun?.color).toBe('#0000FF');
		expect(plainRun?.underline).toBeTruthy();
	});
});
