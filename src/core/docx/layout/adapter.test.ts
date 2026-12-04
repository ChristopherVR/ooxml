import { loadDocx, signedTwips, twips } from '../index';
import JSZip from 'jszip';
import { describe, expect, it } from 'vitest';
import type { DocumentModel, ParagraphStyleCatalog, SectionProperties, TextRun } from '../index';
import { adaptDocumentModel } from './adapter';
import { at } from './test-helpers';
import type { LayoutObject } from './input';
import { latexToOmmlXml } from '../../math/index';
import { suppressesSpacing } from './keep-rules';

function baseModel(overrides: Partial<DocumentModel> = {}): DocumentModel {
	return {
		blocks: [{ type: 'paragraph', id: 'p1', runs: [{ text: 'Hello' }] }],
		page: {
			width: 816,
			height: 1056,
			marginTop: 96,
			marginRight: 96,
			marginBottom: 96,
			marginLeft: 96,
		},
		warnings: [],
		...overrides,
	};
}

describe('adaptDocumentModel', () => {
	it('lays out text with zero character scale inherited from a paragraph style', () => {
		const model = baseModel({
			paragraphStyles: {
				styles: { Body: { id: 'Body', isDefault: true, formatting: {} } },
				docDefaults: {},
				warnings: [],
			},
			characterStyles: {
				styles: {
					Body: {
						id: 'Body',
						isDefault: true,
						type: 'paragraph',
						formatting: { textScalePercent: 0 },
					},
				},
				docDefaults: {},
				warnings: [],
			},
		});
		const block = at(at(adaptDocumentModel(model).sections, 0).blocks, 0);
		if (block.kind !== 'paragraph') throw new Error('Expected a paragraph');
		expect(at(block.runs, 0).textScalePercent).toBeUndefined();
	});
	it('treats explicit and implicit references to the default paragraph style alike', () => {
		const paragraph = {
			type: 'paragraph' as const,
			id: 'implicit',
			runs: [],
			contextualSpacing: true,
		};
		const model = baseModel({
			paragraphStyles: {
				styles: { Body: { id: 'Body', name: 'Body', isDefault: true, formatting: {} } },
				docDefaults: {},
				warnings: [],
			},
			blocks: [paragraph, { ...paragraph, id: 'explicit', style: 'Body' }],
		});
		const blocks = at(adaptDocumentModel(model).sections, 0).blocks;
		const implicit = at(blocks, 0);
		const explicit = at(blocks, 1);
		if (implicit.kind !== 'paragraph' || explicit.kind !== 'paragraph')
			throw new Error('Expected paragraphs');
		expect(suppressesSpacing(implicit, explicit)).toBe(true);
	});
	it('draws equations as sized inline objects that sit on the text baseline', () => {
		const omml = latexToOmmlXml('\\frac{a}{b}', false)!;
		const input = adaptDocumentModel(
			baseModel({
				blocks: [
					{
						type: 'paragraph',
						id: 'math',
						runs: [{ text: 'x ' }, { text: '', equation: { omml, display: false } }],
					},
				],
			}),
		);
		const runs = (
			at(at(input.sections, 0).blocks, 0) as {
				runs: Array<{ object?: LayoutObject; text: string }>;
			}
		).runs;
		const object = runs[1]!.object!;
		expect(runs[1]?.text).toBe('');
		expect(object).toMatchObject({ chart: { label: 'Equation' } });
		expect(object.chart?.svg).toContain('<line');
		expect(object.heightPx).toBeGreaterThan(20);
		expect(object.descentPx).toBeGreaterThan(5);
		expect(object.descentPx).toBeLessThan(object.heightPx);
	});

	it('centres a paragraph that holds only a display equation', () => {
		const omml = latexToOmmlXml('x^2', true)!;
		const input = adaptDocumentModel(
			baseModel({
				blocks: [
					{
						type: 'paragraph',
						id: 'math',
						runs: [{ text: '', equation: { omml, display: true } }],
					},
					{ type: 'paragraph', id: 'text', runs: [{ text: 'plain' }] },
				],
			}),
		);
		const blocks = at(input.sections, 0).blocks as Array<{ align?: string }>;
		expect(blocks[0]?.align).toBe('center');
		expect(blocks[1]?.align).toBeUndefined();
	});

	it.each([
		['<m:dispDef/>', 'center'],
		['<m:dispDef/><m:defJc m:val="right"/>', 'right'],
		['<m:dispDef m:val="0"/>', 'left'],
	])('uses the saved display defaults for a standalone math zone (%s)', async (settings, align) => {
		const w = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
		const m = 'http://schemas.openxmlformats.org/officeDocument/2006/math';
		const math = '<m:oMath><m:r><m:t>x</m:t></m:r></m:oMath>';
		const zip = new JSZip();
		zip.file(
			'word/document.xml',
			`<w:document xmlns:w="${w}" xmlns:m="${m}"><w:body>
				<w:p><w:pPr><w:jc w:val="left"/></w:pPr>${math}</w:p>
				<w:p><w:pPr><w:jc w:val="left"/></w:pPr><w:r><w:t>Text</w:t></w:r>${math}</w:p>
			</w:body></w:document>`,
		);
		zip.file(
			'word/settings.xml',
			`<w:settings xmlns:w="${w}" xmlns:m="${m}"><m:mathPr>${settings}</m:mathPr></w:settings>`,
		);
		const doc = await loadDocx(await zip.generateAsync({ type: 'uint8array' }));
		expect(adaptDocumentModel(doc.model).sections[0]?.blocks).toMatchObject([
			{ align },
			{ align: 'left' },
		]);
	});

	it('keeps a math zone inline when a space or tab shares its paragraph', () => {
		const omml =
			'<m:oMath xmlns:m="http://schemas.openxmlformats.org/officeDocument/2006/math"><m:r><m:t>x</m:t></m:r></m:oMath>';
		const zone = { text: '', equation: { omml, display: false } };
		const paragraph = (id: string, runs: TextRun[]) => ({ type: 'paragraph' as const, id, runs });
		const input = adaptDocumentModel(
			baseModel({
				blocks: [
					paragraph('alone', [zone]),
					paragraph('space', [zone, { text: ' ' }]),
					paragraph('tab', [{ text: '\t' }, zone]),
				],
			}),
		);
		expect(
			(at(input.sections, 0).blocks as Array<{ align?: string }>).map((block) => block.align),
		).toEqual(['center', undefined, undefined]);
	});

	it('keeps equations that cannot be drawn visible as print markers and reports it once', () => {
		const notes: string[] = [];
		const equation = { text: '', equation: { omml: '<m:oMath/>', display: false } };
		const input = adaptDocumentModel(
			baseModel({ blocks: [{ type: 'paragraph', id: 'math', runs: [equation, equation] }] }),
			(note) => notes.push(note),
		);
		expect(at(at(input.sections, 0).blocks, 0)).toMatchObject({
			runs: [{ text: '[Equation]' }, { text: '[Equation]' }],
		});
		expect(notes).toEqual([
			'Equations that cannot be drawn show a marker in Print Layout instead of the typeset equation.',
		]);
	});
	it('produces a single section from model.page when no sections hint is present', () => {
		const input = adaptDocumentModel(baseModel());
		expect(input.sections).toHaveLength(1);
		expect(at(input.sections, 0).page).toMatchObject({
			widthPx: 816,
			heightPx: 1056,
			marginTopPx: 96,
			marginRightPx: 96,
			marginBottomPx: 96,
			marginLeftPx: 96,
		});
		expect(at(input.sections, 0).blocks).toHaveLength(1);
	});

	it('converts table blocks with their nested cell paragraphs', () => {
		const model = baseModel({
			blocks: [
				{
					type: 'table',
					id: 't1',
					rows: [[{ paragraphs: [{ type: 'paragraph', id: 'c1', runs: [{ text: 'Cell' }] }] }]],
				},
			],
		});
		const input = adaptDocumentModel(model);
		const table = at(at(input.sections, 0).blocks, 0);
		expect(table.kind).toBe('table');
		if (table.kind === 'table')
			expect(at(at(at(at(table.rows, 0).cells, 0).paragraphs, 0).runs, 0).text).toBe('Cell');
	});

	it('passes keep-with-next, keep-lines and widow control from styles and direct formatting', () => {
		const catalog: ParagraphStyleCatalog = {
			docDefaults: {},
			styles: { Heading: { id: 'Heading', formatting: { keepNext: true, keepLines: true } } },
			warnings: [],
		};
		const model = baseModel({
			blocks: [
				{ type: 'paragraph', id: 'h', runs: [{ text: 'x' }], style: 'Heading' },
				{
					type: 'paragraph',
					id: 'k',
					runs: [{ text: 'y' }],
					style: 'Heading',
					keepNext: false,
					widowControl: false,
				},
			],
			paragraphStyles: catalog,
		});
		const [heading, cancelled] = at(adaptDocumentModel(model).sections, 0).blocks;
		expect(heading).toMatchObject({ keepNext: true, keepLines: true });
		expect(cancelled).toMatchObject({ keepLines: true, widowControl: false });
		expect((cancelled as { keepNext?: boolean }).keepNext).toBeUndefined();
	});

	it('resolves style-based formatting through resolveParagraphFormatting when a catalog is present', () => {
		const catalog: ParagraphStyleCatalog = {
			docDefaults: {},
			styles: { Body: { id: 'Body', formatting: { align: 'center' } } },
			warnings: [],
		};
		const model = baseModel({
			blocks: [{ type: 'paragraph', id: 'p1', runs: [{ text: 'x' }], style: 'Body' }],
			paragraphStyles: catalog,
		});
		const input = adaptDocumentModel(model);
		const paragraph = at(at(input.sections, 0).blocks, 0);
		expect(paragraph.kind).toBe('paragraph');
		if (paragraph.kind === 'paragraph') expect(paragraph.align).toBe('center');
	});

	it('maps docx-core sections, breaks and pageBreakBefore into layout input', () => {
		const section = (overrides: Partial<SectionProperties>): SectionProperties => ({
			endsAtBlockId: 'p1',
			type: 'nextPage',
			pageWidthTwips: twips(6000),
			pageHeightTwips: twips(15840),
			orientation: 'portrait',
			marginTopTwips: signedTwips(1440),
			marginRightTwips: twips(1440),
			marginBottomTwips: signedTwips(1440),
			marginLeftTwips: twips(1440),
			columns: { count: 1, equalWidth: true },
			...overrides,
		});
		const model: DocumentModel = {
			...baseModel({
				blocks: [
					{ type: 'paragraph', id: 'p1', runs: [{ text: 'A' }, { text: '', break: 'page' }] },
					{ type: 'paragraph', id: 'p2', runs: [{ text: 'B' }], pageBreakBefore: true },
				],
			}),
			sections: [
				section({}),
				section({
					endsAtBlockId: 'p2',
					type: 'continuous',
					columns: { count: 2, spacingTwips: twips(180), equalWidth: true },
				}),
			],
		};
		const input = adaptDocumentModel(model);
		expect(input.sections).toHaveLength(2);
		expect(at(input.sections, 0).page.widthPx).toBe(400);
		expect(at(input.sections, 0).page.marginTopPx).toBe(96);
		expect(at(input.sections, 0).blocks).toHaveLength(1);
		expect(at(input.sections, 0).break).toBeUndefined();
		expect(at(input.sections, 1).columns).toEqual({ count: 2, gapPx: 12 });
		expect(at(input.sections, 1).break).toBe('continuous');
		const first = at(at(input.sections, 0).blocks, 0);
		if (first.kind === 'paragraph') expect(at(first.runs, 1).breakAfter).toBe('page');
		const second = at(at(input.sections, 1).blocks, 0);
		if (second.kind === 'paragraph') expect(second.pageBreakBefore).toBe(true);
	});
});

describe('adaptDocumentModel key presence', () => {
	it('omits unresolved run and paragraph properties instead of writing undefined keys', () => {
		const paragraph = at(at(adaptDocumentModel(baseModel()).sections, 0).blocks, 0);
		if (paragraph.kind !== 'paragraph') throw new Error('Expected a paragraph');
		const undefinedKeys = [paragraph, ...paragraph.runs].flatMap((node) =>
			Object.entries(node)
				.filter(([, value]) => value === undefined)
				.map(([key]) => key),
		);
		expect(undefinedKeys).toEqual([]);
	});
});
