import { beforeAll, describe, expect, it } from 'vitest';
import type { DocumentModel, Paragraph } from './model';
import type { NumberingCatalog } from './numbering-model';
import {
	computeListLabels,
	displayListLabel,
	formatListNumber,
	loadListNumberFormats,
	resolveParagraphNumbering,
} from './numbering-format';
import { cardinalWords, letterLabel, ordinalWords, romanNumeral } from './numbering-text';
import { at, must } from './test-support/access';
import { twips } from './units';

// The formats beyond the Western ones load on demand, as `loadDocx` loads them.
beforeAll(() => loadListNumberFormats());
import { parseParagraphStyleCatalog } from './paragraph-styles';
import { adaptDocumentModel } from './layout/adapter';

function page() {
	return {
		width: 816,
		height: 1056,
		marginTop: 96,
		marginRight: 96,
		marginBottom: 96,
		marginLeft: 96,
	};
}
function paragraph(id: string, numId?: number, level = 0): Paragraph {
	return {
		type: 'paragraph',
		id,
		runs: [{ text: id }],
		...(numId !== undefined ? { numbering: { numId, level } } : {}),
	};
}
function catalogWith(overrides: Partial<NumberingCatalog> = {}): NumberingCatalog {
	return {
		abstractNums: {
			'0': {
				id: '0',
				levels: {
					0: { level: 0, start: 1, numFmt: 'decimal', lvlText: '%1.', suffix: 'tab' },
					1: { level: 1, start: 1, numFmt: 'lowerLetter', lvlText: '%2)', suffix: 'tab' },
				},
			},
			'9': {
				id: '9',
				levels: { 0: { level: 0, start: 1, numFmt: 'bullet', lvlText: '•', suffix: 'tab' } },
			},
		},
		nums: { '1': { id: '1', abstractNumId: '0' }, '2': { id: '2', abstractNumId: '9' } },
		warnings: [],
		...overrides,
	};
}

describe('numbering-text formatters', () => {
	it.each([
		['ideographTraditional', 3, '丙'],
		['ideographZodiacTraditional', 60, '癸亥'],
		['ideographDigital', 101, '一〇一'],
		['taiwaneseCounting', 101, '一○一'],
		['taiwaneseCountingThousand', 101, '一百零一'],
		['taiwaneseCountingThousand', 20, '二十'],
		// Word 16 writes the simplified counting zero as 〇 (U+3007), see numbering-word-formats.test.ts.
		['chineseCountingThousand', 10001, '一万〇一'],
		['ideographLegalTraditional', 11, '壹拾壹'],
		['chineseLegalSimplified', 204, '贰佰零肆'],
	] as const)('formats %s at %d as %s', (format, value, label) => {
		expect(formatListNumber(format, value)).toBe(label);
	});

	it('renders roman numerals and repeating letters', () => {
		expect(romanNumeral(1994)).toBe('MCMXCIV');
		expect(letterLabel(1)).toBe('a');
		expect(letterLabel(26)).toBe('z');
		expect(letterLabel(27)).toBe('aa');
		expect(letterLabel(52)).toBe('zz');
	});

	it('renders cardinal and ordinal words', () => {
		expect(cardinalWords(0)).toBe('zero');
		expect(cardinalWords(21)).toBe('twenty-one');
		expect(cardinalWords(101)).toBe('one hundred one');
		expect(ordinalWords(1)).toBe('first');
		expect(ordinalWords(21)).toBe('twenty-first');
		expect(ordinalWords(12)).toBe('twelfth');
	});

	it('formats list numbers per Word numFmt token', () => {
		expect(formatListNumber('decimalZero', 3)).toBe('03');
		expect(formatListNumber('upperRoman', 9)).toBe('IX');
		expect(formatListNumber('upperLetter', 2)).toBe('B');
		expect(formatListNumber('ordinal', 2)).toBe('2nd');
		expect(formatListNumber('bullet', 1)).toBe('');
		expect(formatListNumber('chicago', 4)).toBe('§');
	});
});

it('uses the numbering level indent before an ancestor indent but honors the numbered style and its descendants', () => {
	const styles =
		parseParagraphStyleCatalog(`<w:styles xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
		<w:style w:type="paragraph" w:styleId="Parent"><w:pPr><w:ind w:left="4800"/></w:pPr></w:style>
		<w:style w:type="paragraph" w:styleId="Numbered"><w:basedOn w:val="Parent"/><w:pPr><w:numPr><w:numId w:val="1"/></w:numPr></w:pPr></w:style>
		<w:style w:type="paragraph" w:styleId="Child"><w:basedOn w:val="Numbered"/><w:pPr><w:ind w:left="2400"/></w:pPr></w:style>
	</w:styles>`);
	const numbering = catalogWith();
	numbering.abstractNums['0']!.levels[0]!.indentLeftTwips = twips(360);
	const document: DocumentModel = {
		page: page(),
		warnings: [],
		paragraphStyles: styles,
		numberingCatalog: numbering,
		blocks: [
			{ ...paragraph('a'), style: 'Numbered' },
			{ ...paragraph('b'), style: 'Child' },
		],
	};
	const blocks = adaptDocumentModel(document).sections[0]?.blocks ?? [];
	expect(
		blocks.map((block) => (block.kind === 'paragraph' ? block.indentLeftTwips : undefined)),
	).toEqual([360, 2400]);
});

describe('computeListLabels', () => {
	it('only skips empty paragraphs that carry a section break', () => {
		const section = {
			type: 'nextPage' as const,
			pageWidthTwips: twips(12240),
			pageHeightTwips: twips(15840),
			orientation: 'portrait' as const,
			marginTopTwips: twips(1440),
			marginRightTwips: twips(1440),
			marginBottomTwips: twips(1440),
			marginLeftTwips: twips(1440),
			columns: { count: 1, equalWidth: true },
		};
		const empty = (id: string): Paragraph => ({ ...paragraph(id, 1), runs: [{ text: '' }] });
		const model: DocumentModel = {
			blocks: [
				empty('empty-break'),
				{
					...empty('field-break'),
					runs: [{ text: '', field: { instr: 'MERGEFIELD example', simple: true } }],
				},
				paragraph('text-break', 1),
				empty('empty-list-item'),
				empty('last-item'),
			],
			sections: ['empty-break', 'field-break', 'text-break', 'last-item'].map((endsAtBlockId) => ({
				...section,
				endsAtBlockId,
			})),
			page: page(),
			warnings: [],
			numberingCatalog: catalogWith(),
		};
		expect([...computeListLabels(model)].map(([id, label]) => [id, label.text])).toEqual([
			['field-break', '1.'],
			['text-break', '2.'],
			['empty-list-item', '3.'],
			['last-item', '4.'],
		]);
	});

	it('numbers a simple list in document order and restarts a new numId at 1', () => {
		const model: DocumentModel = {
			blocks: [paragraph('a', 1, 0), paragraph('b', 1, 0), paragraph('c', 1, 0)],
			page: page(),
			warnings: [],
			numberingCatalog: catalogWith(),
		};
		const labels = computeListLabels(model);
		expect(labels.get('a')?.text).toBe('1.');
		expect(labels.get('b')?.text).toBe('2.');
		expect(labels.get('c')?.text).toBe('3.');
	});

	it('draws no marker for a level past the ninth, as Word does', () => {
		const levels = catalogWith().abstractNums['0']!.levels;
		levels[8] = { level: 8, start: 1, numFmt: 'lowerRoman', lvlText: '%9.', suffix: 'tab' };
		const model: DocumentModel = {
			blocks: [paragraph('a', 1, 8), paragraph('b', 1, 12)],
			page: page(),
			warnings: [],
			numberingCatalog: catalogWith({
				abstractNums: { '0': { id: '0', levels } },
			}),
		};
		const labels = computeListLabels(model);
		expect(labels.get('a')?.text).toBe('i.');
		expect(labels.has('b')).toBe(false);
	});

	it('tracks independent multilevel counters and restarts deeper levels by default', () => {
		const model: DocumentModel = {
			blocks: [
				paragraph('a', 1, 0),
				paragraph('a1', 1, 1),
				paragraph('a2', 1, 1),
				paragraph('b', 1, 0),
				paragraph('b1', 1, 1),
			],
			page: page(),
			warnings: [],
			numberingCatalog: catalogWith(),
		};
		const labels = computeListLabels(model);
		expect(labels.get('a')?.text).toBe('1.');
		expect(labels.get('a1')?.text).toBe('a)');
		expect(labels.get('a2')?.text).toBe('b)');
		expect(labels.get('b')?.text).toBe('2.');
		// Level 1 restarts to "a)" because level 0 advanced.
		expect(labels.get('b1')?.text).toBe('a)');
	});

	it('ignores an out-of-range restart trigger and uses the default previous level', () => {
		const catalog = catalogWith({
			abstractNums: {
				'0': {
					id: '0',
					levels: {
						0: { level: 0, start: 1, numFmt: 'decimal', lvlText: '%1.', suffix: 'tab' },
						1: {
							level: 1,
							start: 1,
							numFmt: 'decimal',
							lvlText: '%2.',
							suffix: 'tab',
							lvlRestart: 5,
						},
					},
				},
			},
			nums: { '1': { id: '1', abstractNumId: '0' } },
		});
		const model: DocumentModel = {
			blocks: [
				paragraph('a', 1, 0),
				paragraph('a1', 1, 1),
				paragraph('b', 1, 0),
				paragraph('b1', 1, 1),
			],
			page: page(),
			warnings: [],
			numberingCatalog: catalog,
		};
		const labels = computeListLabels(model);
		expect(labels.get('a1')?.text).toBe('1.');
		// The invalid trigger is ignored, so this falls back to the previous level.
		expect(labels.get('b1')?.text).toBe('1.');
		expect(at(must(catalog.abstractNums['0'], 'abstract numbering 0').levels, 1).lvlRestart).toBe(
			5,
		);
	});

	it('renders bullet levels using the literal lvlText glyph without counting', () => {
		const model: DocumentModel = {
			blocks: [paragraph('a', 2, 0), paragraph('b', 2, 0)],
			page: page(),
			warnings: [],
			numberingCatalog: catalogWith(),
		};
		const labels = computeListLabels(model);
		expect(labels.get('a')?.text).toBe('•');
		expect(labels.get('b')?.text).toBe('•');
	});

	it('forces decimal placeholders when the level uses legal numbering', () => {
		const catalog = catalogWith({
			abstractNums: {
				'0': {
					id: '0',
					levels: {
						0: { level: 0, start: 1, numFmt: 'upperRoman', lvlText: '%1.', suffix: 'tab' },
						1: {
							level: 1,
							start: 1,
							numFmt: 'lowerLetter',
							lvlText: '%1.%2.',
							suffix: 'tab',
							isLgl: true,
						},
					},
				},
			},
			nums: { '1': { id: '1', abstractNumId: '0' } },
		});
		const model: DocumentModel = {
			blocks: [paragraph('a', 1, 0), paragraph('a1', 1, 1)],
			page: page(),
			warnings: [],
			numberingCatalog: catalog,
		};
		const labels = computeListLabels(model);
		expect(labels.get('a')?.text).toBe('I.');
		expect(labels.get('a1')?.text).toBe('1.1.');
	});

	it('resolves numbering inherited from a paragraph style and blocks it via an explicit numId=0 override', () => {
		const model: DocumentModel = {
			blocks: [
				{ type: 'paragraph', id: 'a', runs: [{ text: 'a' }], style: 'ListParagraph' },
				{
					type: 'paragraph',
					id: 'b',
					runs: [{ text: 'b' }],
					style: 'ListParagraph',
					numbering: { numId: 0, level: 0 },
				},
			],
			page: page(),
			warnings: [],
			numberingCatalog: catalogWith(),
			paragraphStyles: {
				docDefaults: {},
				styles: {
					ListParagraph: { id: 'ListParagraph', formatting: {}, numbering: { numId: 1, level: 0 } },
				},
				warnings: [],
			},
		};
		expect(resolveParagraphNumbering(model.blocks[0] as Paragraph, model.paragraphStyles)).toEqual({
			numId: 1,
			level: 0,
		});
		const labels = computeListLabels(model);
		expect(labels.get('a')?.text).toBe('1.');
		expect(labels.has('b')).toBe(false);
	});

	it('flattens table cell paragraphs into document order', () => {
		const model: DocumentModel = {
			blocks: [
				{
					type: 'table',
					id: 't',
					rows: [
						[
							{ paragraphs: [paragraph('cell-a', 1, 0)] },
							{ paragraphs: [paragraph('cell-b', 1, 0)] },
						],
					],
				},
				paragraph('after', 1, 0),
			],
			page: page(),
			warnings: [],
			numberingCatalog: catalogWith(),
		};
		const labels = computeListLabels(model);
		expect(labels.get('cell-a')?.text).toBe('1.');
		expect(labels.get('cell-b')?.text).toBe('2.');
		expect(labels.get('after')?.text).toBe('3.');
	});
});

describe('displayListLabel', () => {
	it("shows symbol-font bullets as their font's Unicode pictures (issue #366)", () => {
		// Word 16's PDF of the same bullets reads U+2212, U+2022, U+2192 and U+2713.
		expect(displayListLabel('', 'Symbol')).toBe('−');
		expect(displayListLabel('', 'Symbol')).toBe('•');
		expect(displayListLabel('', 'Symbol')).toBe('→');
		expect(displayListLabel('', 'Wingdings')).toBe('✓');
		expect(displayListLabel('', 'Wingdings')).toBe('▪');
		// A byte code in a symbol font is the same picture.
		expect(displayListLabel('§', 'Wingdings')).toBe('▪');
	});

	it('keeps known library bullets without a symbol font and text bullets as they are', () => {
		expect(displayListLabel('')).toBe('✓');
		expect(displayListLabel('')).toBe('•');
		expect(displayListLabel('o', 'Courier New')).toBe('o');
		expect(displayListLabel('%1.', 'Calibri')).toBe('%1.');
	});
});
