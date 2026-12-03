import { describe, expect, it } from 'vitest';
import { computeListLabels, parseNumberingCatalog, type DocumentModel } from '../index';
import { parseBlocksFromContainer } from '../block-parser';
import { parseXml } from '../xml';
import { adaptDocumentModel, createFakeMeasurer, layoutParagraph, placeTab, ptToPx } from './index';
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

describe('tabs, line height, symbols, bullets, and list numbering (#586, #590, #602, #603, #605-#607)', () => {
	it('#606: advances past the 11th default tab stop with w:defaultTabStop 709', () => {
		const stopPx = (709 * 96) / 1440;
		let pos = 0;
		for (let i = 1; i <= 13; i++) {
			const tab = placeTab(pos, [], undefined, 0, 0, stopPx);
			expect(tab.widthPx).toBeGreaterThan(stopPx * 0.9);
			pos += tab.widthPx;
			expect(pos).toBeCloseTo(i * stopPx, 6);
		}
	});

	it('#605: lets trailing spaces hang past a right tab stop', () => {
		const base: LayoutParagraph = {
			kind: 'paragraph',
			id: 'p1',
			tabStops: [{ posPx: 300, align: 'right' }],
			runs: [
				{ text: 'Label', fontSizePt: 10 },
				{ text: '\t', fontSizePt: 10 },
				{ text: '1,234.00', fontSizePt: 10 },
			],
		};
		const withSpace: LayoutParagraph = {
			...base,
			id: 'p2',
			runs: [...base.runs, { text: ' ', fontSizePt: 10 }],
		};
		const a = layoutParagraph(base, 400, measurer, () => {});
		const b = layoutParagraph(withSpace, 400, measurer, () => {});
		const endOf = (res: ReturnType<typeof layoutParagraph>) => {
			const frag = res.lines[0]!.fragments.find((f) => f.text === '1,234.00')!;
			return frag.xPx + frag.widthPx;
		};
		expect(endOf(b)).toBeCloseTo(endOf(a), 4);
	});

	it('#605: lets trailing spaces hang past a right tab stop before the next tab too', () => {
		const runs = (tail: string) => [
			{ text: 'Label', fontSizePt: 10 },
			{ text: '	', fontSizePt: 10 },
			{ text: `1,234.00${tail}`, fontSizePt: 10 },
			{ text: '	', fontSizePt: 10 },
			{ text: 'x', fontSizePt: 10 },
		];
		const paragraph = (id: string, tail: string): LayoutParagraph => ({
			kind: 'paragraph',
			id,
			tabStops: [{ posPx: 300, align: 'right' }],
			runs: runs(tail),
		});
		const endOf = (res: ReturnType<typeof layoutParagraph>) => {
			const frag = res.lines[0]!.fragments.find((f) => f.text.startsWith('1,234.00'))!;
			return frag.xPx + measurer.widthOf('1,234.00', { family: 'Calibri', sizePx: (10 * 96) / 72 });
		};
		const a = layoutParagraph(paragraph('p1', ''), 400, measurer, () => {});
		const b = layoutParagraph(paragraph('p2', ' '), 400, measurer, () => {});
		expect(endOf(b)).toBeCloseTo(endOf(a), 4);
	});

	it('justifies the whole line when it ends at a tab that wraps after a right-tab segment', () => {
		const paragraph = (align: 'justify' | 'left'): LayoutParagraph => ({
			kind: 'paragraph',
			id: align,
			align,
			tabStops: [{ posPx: 380, align: 'right' }],
			runs: [
				{ text: '	', fontSizePt: 10 },
				{ text: 'Title of the generic case ', fontSizePt: 10 },
				{ text: '	', fontSizePt: 10 },
				{ text: 'Second part', fontSizePt: 10 },
			],
		});
		const firstLine = (align: 'justify' | 'left') => {
			const res = layoutParagraph(paragraph(align), 400, measurer, () => {});
			expect(res.lines).toHaveLength(2);
			return res.lines[0]!.fragments.filter((f) => f.text.trim());
		};
		const justified = firstLine('justify');
		expect(justified[0]!.xPx).toBeCloseTo(0, 4);
		const last = justified.at(-1)!;
		expect(last.xPx + last.widthPx).toBeCloseTo(400, 1);
		const left = firstLine('left');
		expect(left.at(-1)!.xPx + left.at(-1)!.widthPx).toBeCloseTo(380, 1);
	});

	it('keeps the tabs of a justified tab-only line that has no space to stretch', () => {
		const paragraph = (align: 'justify' | 'left'): LayoutParagraph => ({
			kind: 'paragraph',
			id: align,
			align,
			tabStops: [{ posPx: 380, align: 'right' }],
			runs: [{ text: 'Name	Value	Next', fontSizePt: 10 }],
		});
		const words = (align: 'justify' | 'left') => {
			const res = layoutParagraph(paragraph(align), 400, measurer, () => {});
			expect(res.lines).toHaveLength(2);
			return res.lines[0]!.fragments.filter((f) => f.text.trim());
		};
		const justified = words('justify');
		const value = justified.find((f) => f.text === 'Value')!;
		expect(value.xPx + value.widthPx).toBeCloseTo(380, 1);
		expect(justified.map((f) => [f.text, f.xPx])).toEqual(
			words('left').map((f) => [f.text, f.xPx]),
		);
	});

	it('#602: ignores the font size of a tab-only run when computing line height', () => {
		const normal: LayoutParagraph = {
			kind: 'paragraph',
			id: 'p1',
			runs: [
				{ text: 'A', fontSizePt: 10 },
				{ text: '\t', fontSizePt: 10 },
				{ text: 'B', fontSizePt: 10 },
			],
		};
		const bigTab: LayoutParagraph = {
			kind: 'paragraph',
			id: 'p2',
			runs: [
				{ text: 'A', fontSizePt: 10 },
				{ text: '\t', fontSizePt: 24 },
				{ text: 'B', fontSizePt: 10 },
			],
		};
		const a = layoutParagraph(normal, 400, measurer, () => {});
		const b = layoutParagraph(bigTab, 400, measurer, () => {});
		expect(b.lines[0]!.heightPx).toBeCloseTo(a.lines[0]!.heightPx, 4);
	});

	it('uses the paragraph mark for blank space runs while keeping nonbreaking spaces at their size', () => {
		const characters = [' ', '\u2002', '\u2003', '\u2005', '\u00A0', '\u2000', '\u202F'];
		const paragraphs = characters.map(
			(space) =>
				'<w:p><w:pPr><w:rPr><w:sz w:val="24"/></w:rPr></w:pPr>' +
				'<w:r><w:rPr><w:sz w:val="96"/></w:rPr>' +
				'<w:t xml:space="preserve">' +
				space +
				'</w:t></w:r></w:p>',
		);
		const blocks = parseBlocksFromContainer(
			parseXml(
				'<w:body xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">' +
					'<w:p><w:pPr><w:rPr><w:sz w:val="24"/></w:rPr></w:pPr></w:p>' +
					paragraphs.join('') +
					'</w:body>',
			).documentElement!,
		);
		const adapted = adaptDocumentModel(minimalModel(blocks)).sections[0]!.blocks;
		const heights = adapted.map((block) => {
			if (block.kind !== 'paragraph') throw new Error('Expected a paragraph');
			return layoutParagraph(block, 400, measurer, () => {}).lines[0]!.heightPx;
		});
		expect(heights.slice(1, 5)).toEqual(Array<number>(4).fill(heights[0]!));
		for (const height of heights.slice(5)) expect(height).toBeGreaterThan(heights[0]!);
	});

	it('#603: keeps at least the paragraph mark font height on an empty numbered paragraph', () => {
		const emptyNumbered: LayoutParagraph = {
			kind: 'paragraph',
			id: 'p1',
			emptyLineFont: { family: 'Segoe UI', sizePx: ptToPx(12), bold: false, italic: false },
			runs: [
				{ text: '1.\t', fontSizePt: 6, synthetic: true, marker: { length: 2, alignment: 'left' } },
			],
		};
		const emptyPlain: LayoutParagraph = {
			kind: 'paragraph',
			id: 'p2',
			emptyLineFont: { family: 'Segoe UI', sizePx: ptToPx(12), bold: false, italic: false },
			runs: [],
		};
		const a = layoutParagraph(emptyNumbered, 400, measurer, () => {});
		const b = layoutParagraph(emptyPlain, 400, measurer, () => {});
		expect(a.lines[0]!.heightPx).toBeGreaterThanOrEqual(b.lines[0]!.heightPx - 1e-4);
	});

	it('#586: preserves U+F0xx bullet code when the host supplies the symbol-encoded font', () => {
		const numberingCatalog = parseNumberingCatalog(
			`<w:numbering xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
				<w:abstractNum w:abstractNumId="1">
					<w:lvl w:ilvl="0">
						<w:start w:val="1"/>
						<w:numFmt w:val="bullet"/>
						<w:lvlText w:val="&#xF0D8;"/>
						<w:rPr><w:rFonts w:ascii="Wingdings" w:hAnsi="Wingdings"/></w:rPr>
					</w:lvl>
				</w:abstractNum>
				<w:num w:numId="1"><w:abstractNumId w:val="1"/></w:num>
			</w:numbering>`,
		);
		const model = minimalModel(
			[
				{
					type: 'paragraph',
					id: 'p1',
					numbering: { numId: 1, level: 0 },
					runs: [{ text: 'Item' }],
				},
			],
			{ numberingCatalog },
		);
		const withFont = adaptDocumentModel(model, () => {}, {
			hasSymbolFont: (f) => f.toLowerCase() === 'wingdings',
		});
		const withoutFont = adaptDocumentModel(model);
		const markerWith = (withFont.sections[0]!.blocks[0] as LayoutParagraph).runs[0]!;
		const markerWithout = (withoutFont.sections[0]!.blocks[0] as LayoutParagraph).runs[0]!;
		expect(markerWith.text.startsWith('\uF0D8')).toBe(true);
		expect(markerWithout.text.startsWith('\u27A2')).toBe(true);
	});

	it('#590: shares list counters per w:abstractNum and applies startOverride once per w:num', () => {
		const numberingCatalog = parseNumberingCatalog(
			`<w:numbering xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
				<w:abstractNum w:abstractNumId="1">
					<w:lvl w:ilvl="0">
						<w:start w:val="1"/>
						<w:numFmt w:val="decimal"/>
						<w:lvlText w:val="%1."/>
					</w:lvl>
				</w:abstractNum>
				<w:num w:numId="9"><w:abstractNumId w:val="1"/></w:num>
				<w:num w:numId="10">
					<w:abstractNumId w:val="1"/>
					<w:lvlOverride w:ilvl="0"><w:startOverride w:val="1"/></w:lvlOverride>
				</w:num>
			</w:numbering>`,
		);
		// Group D: 9, 9, 10, 9, 10, 9 -> 1., 2., 1., 2., 3., 4.
		const numIds = [9, 9, 10, 9, 10, 9];
		const model = minimalModel(
			numIds.map((numId, i) => ({
				type: 'paragraph',
				id: `p${i}`,
				numbering: { numId, level: 0 },
				runs: [{ text: `item ${i}` }],
			})),
			{ numberingCatalog },
		);
		const labels = computeListLabels(model);
		expect(numIds.map((_, i) => labels.get(`p${i}`)?.text)).toEqual([
			'1.',
			'2.',
			'1.',
			'2.',
			'3.',
			'4.',
		]);
	});

	it('#607: draws each w:sym in its own w:font when a single run holds multiple w:sym elements', () => {
		const body = parseXml(
			`<w:body xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
				<w:p><w:r>
					<w:sym w:font="Wingdings" w:char="F0D8"/>
					<w:t>hi</w:t>
					<w:sym w:font="Symbol" w:char="F0B7"/>
				</w:r></w:p>
			</w:body>`,
		).documentElement;
		const parsed = parseBlocksFromContainer(body);
		const adapted = adaptDocumentModel(minimalModel(parsed));
		const runs = (adapted.sections[0]!.blocks[0] as LayoutParagraph).runs;
		expect(runs.map((r) => [r.text, r.fontFamily])).toEqual([
			['\uF0D8', 'Wingdings'],
			['hi', undefined],
			['\uF0B7', 'Symbol'],
		]);
	});
});
