import { readFile } from 'node:fs/promises';
import { describe, expect, it } from 'vitest';
import JSZip from 'jszip';
import { loadDocx } from '../index';
import { layoutDocumentModel } from './layout';
import { layoutParagraph } from './paragraph-layout';
import { flowStory } from './story-flow';
import type { TextMeasurer } from './measure';

// Half an em per character, so every width is exact and no font file is needed.
const measurer: TextMeasurer = {
	widthOf: (text, font) => text.length * font.sizePx * 0.5,
	lineHeightOf: (font) => font.sizePx * 1.15,
};

async function lines(name: string, textMeasurer: TextMeasurer = measurer) {
	const { model } = await loadDocx(
		await readFile(new URL(`./fixtures/word-layout-reports/${name}.docx`, import.meta.url)),
	);
	const { pages } = layoutDocumentModel(model, textMeasurer);
	return pages.flatMap((page) =>
		page.columns.flatMap((column) =>
			column.blocks.flatMap((block) => (block.kind === 'paragraph' ? block.lines : [])),
		),
	);
}
type Line = Awaited<ReturnType<typeof lines>>[number];
const words = (line: Line) =>
	line.fragments
		.filter((f) => f.text.trim())
		.map((f) => ({ text: f.text, x: f.xPx, w: f.widthPx }));
/** Where the last fragment of the line ends. */
const end = (line: Line) => {
	const last = line.fragments.at(-1)!;
	return last.xPx + last.widthPx;
};

describe('tab stops inherited from paragraph styles (#414)', () => {
	it('places the tabs at the stops the style defines, as with direct stops', async () => {
		const [style, derived] = await lines('issue-414-style-tab-stops');
		const [direct] = await lines('issue-414-direct-tab-stops');
		expect(words(style!)).toEqual(words(direct!));
		const [, value] = words(style!);
		// 4536 twips = 302.4 px; the right stop at 9070 twips = 604.67 px.
		expect(value!.x).toBeCloseTo(302.4, 1);
		expect(end(style!)).toBeCloseTo(604.67, 1);
		// A derived style clears 4536, adds 2000 and keeps 9070.
		expect(words(derived!)[1]!.x).toBeCloseTo(133.33, 1);
		expect(end(derived!)).toBeCloseTo(604.67, 1);
	});
});

const texts = (lineList: Line[]) =>
	lineList.map((line) => line.fragments.map((f) => f.text).join(''));

describe('a right tab stop past the right margin (#385)', () => {
	it('ends the text at the margin on one line, as with a stop at the margin', async () => {
		const bug = await lines('issue-385-right-tab-past-margin');
		const control = await lines('issue-385-right-tab-at-margin');
		expect(control).toHaveLength(3);
		expect(bug).toHaveLength(3);
		// 9070 twips of text area = 604.67 px.
		for (const line of [...bug, ...control]) expect(end(line)).toBeCloseTo(604.67, 1);
		expect(texts(bug)).toEqual(texts(control));
	});
});

describe('text after a right tab that ends at the right margin (#404)', () => {
	it('keeps every tabbed and positional-tab paragraph on one line', async () => {
		// The widths are exact here: the stop and the summed words differ only in the last bits.
		expect(await lines('issue-404-tab-stop-one-twip-inside')).toHaveLength(5);
		// Five paragraphs with a tab stop at 9072 twips and five with a right `w:ptab`.
		expect(await lines('issue-404-tab-stop-at-margin')).toHaveLength(10);
	});

	// 10 px per character, 'W' 1 pt (1.333 px) wider.
	const wide: TextMeasurer = {
		widthOf: (text) => [...text].reduce((sum, c) => sum + (c === 'W' ? 11.333333 : 10), 0),
		lineHeightOf: () => 20,
	};
	const tabbed = (value: string, align: 'right' | 'center' = 'right') =>
		layoutParagraph(
			{
				kind: 'paragraph',
				id: 'p',
				runs: [{ text: `a	${value}` }],
				tabStops: [{ posPx: 200, align }],
			},
			200,
			wide,
			() => {},
		).lines.map((line) => line.fragments.map((f) => f.text).join(''));

	it('still wraps text that overflows the margin by 1 pt', () => {
		expect(tabbed('b'.repeat(18) + 'W')).toHaveLength(2);
		expect(tabbed('b'.repeat(19))).toEqual(['a' + 'b'.repeat(19)]);
	});
});

describe('a right tab stop in the right indent (M-106)', () => {
	// Word's table of contents styles: a 360 twip (24 px) right indent and the page numbers on a
	// right stop at the margin. The number keeps its stop, in the indent, beside a title that
	// fills the line up to the indent.
	const toc = (title: string) =>
		layoutParagraph(
			{
				kind: 'paragraph',
				id: 'p',
				runs: [{ text: `${title}	13` }],
				indentRightTwips: 360 as never,
				tabStops: [{ posPx: 200, align: 'right', leader: 'dot' }],
			},
			200,
			{
				widthOf: (text) => [...text].filter((c) => c !== '\t').length * 10,
				lineHeightOf: () => 20,
			},
			() => {},
		);
	it('keeps the page number on the title line, ending at the stop', () => {
		const result = toc('a'.repeat(17));
		expect(result.lines).toHaveLength(1);
		const number = result.lines[0]!.fragments.find((fragment) => fragment.text === '13')!;
		expect(number.xPx + number.widthPx).toBeCloseTo(200, 3);
	});
	it('still wraps a title that runs into the indent', () => {
		expect(toc('a'.repeat(18)).lines).toHaveLength(2);
	});
});

describe('a left tab whose following text does not fit (#420)', () => {
	// 1134 and 3000 twips from the margin, 75.6 and 200 px.
	it('moves the tab to the next line, to the first stop', async () => {
		const bug = await lines('issue-420-left-tab-text-does-not-fit');
		expect(texts(bug)).toEqual([
			'Stops at 1134 and 8000 twips',
			'Extraordinarily long words follow',
			'Stops at 3000 and 8000 twips',
			'Extraordinarily long words follow',
		]);
		const second = (line: Line) => words(line).find((word) => word.text === 'Extraordinarily')!;
		expect(second(bug[1]!).x).toBeCloseTo(75.6, 1);
		expect(second(bug[3]!).x).toBeCloseTo(200, 1);
	});

	it('keeps the text on the line when it fits after the last stop', async () => {
		const control = await lines('issue-420-left-tab-text-fits-control');
		expect(control).toHaveLength(2);
		expect(words(control[0]!).at(-1)!.x).toBeCloseTo(533.33, 1);
	});
});

// R-coupure-pied-17.docx (Word 16): the footer of doc 17 (text, two tabs, then « 10/29 » as page fields,
// as text runs, or as one run) in a right-aligned paragraph. Whatever its runs, the word that does not
// fit takes the tab before it to the next line: the first line ends at the right stop, not past it.
describe('a left tab before a word split across runs that does not fit', () => {
	const W = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
	const r = (text: string) => `<w:r><w:t xml:space="preserve">${text}</w:t></w:r>`;
	const tab = '<w:r><w:tab/></w:r>';
	const field = (instr: string, result: string, lock = ' w:fldLock="1"') =>
		`<w:r><w:fldChar w:fldCharType="begin"${lock}/></w:r><w:r><w:instrText> ${instr} </w:instrText></w:r>` +
		`<w:r><w:fldChar w:fldCharType="separate"/></w:r>${r(result)}<w:r><w:fldChar w:fldCharType="end"/></w:r>`;
	const ends = {
		word: r('10/29'),
		runs: r('10') + r('/') + r('29'),
		fields: field('PAGE', '10') + r('/') + field('NUMPAGES', '29'),
		dynamic: field('PAGE', '10', '') + r('/') + field('NUMPAGES', '12', ''),
	};
	async function firstLines(story = false) {
		const ppr =
			'<w:pPr><w:tabs><w:tab w:val="center" w:pos="4536"/><w:tab w:val="right" w:pos="9072"/></w:tabs>' +
			'<w:spacing w:after="0"/><w:ind w:left="2160" w:right="100"/><w:jc w:val="right"/></w:pPr>';
		const body = Object.values(ends)
			.map(
				(end) =>
					`<w:p>${ppr}${r('[Indiquer le Nom du projet] -Accord de consortium')}${tab}${tab}${end}</w:p>`,
			)
			.join('');
		const zip = new JSZip();
		zip.file(
			'word/document.xml',
			`<w:document xmlns:w="${W}"><w:body>${body}<w:sectPr><w:pgSz w:w="11906" w:h="16838"/>` +
				'<w:pgMar w:top="851" w:right="1077" w:bottom="851" w:left="1077" w:header="709" w:footer="709" w:gutter="0"/></w:sectPr></w:body></w:document>',
		);
		zip.file(
			'word/settings.xml',
			`<w:settings xmlns:w="${W}"><w:defaultTabStop w:val="709"/></w:settings>`,
		);
		const { model } = await loadDocx(await zip.generateAsync({ type: 'uint8array' }));
		const measurer: TextMeasurer = {
			widthOf: (text, font) => [...text].length * font.sizePx * 0.507,
			lineHeightOf: (font) => font.sizePx * 1.22,
		};
		// As a footer of page 10 of 12: the page fields hold that page's values.
		const blocks = story
			? flowStory(model, model.blocks, 9752 / 15, measurer, {}, () => {}).storyPage!.columns[0]!
					.blocks
			: layoutDocumentModel(model, measurer).pages[0]!.columns[0]!.blocks;
		return blocks.map((block) =>
			block.kind === 'paragraph'
				? block.lines.map((line) => line.fragments.map((f) => f.text || '⇥').join(''))
				: [],
		);
	}
	it('moves the tab with the word, as for a word in one run', async () => {
		const [word, runs, fields] = await firstLines();
		expect(word![0]!.endsWith('consortium⇥')).toBe(true);
		expect(runs).toEqual(word);
		expect(fields).toEqual(word);
	});

	// In a footer (R-champs-dynamiques-17 and doc 17 from page 10), Word breaks « 10/12 » after the slash,
	// at the edge of the NUMPAGES field, and keeps the tabs and « 10/ » on the first line.
	it('breaks at the edge of a page number field in a footer', async () => {
		const [word, , , dynamic] = await firstLines(true);
		expect(word![0]!.endsWith('consortium⇥')).toBe(true);
		expect(dynamic).toEqual(['[Indiquer le Nom du projet] -Accord de consortium⇥⇥10/', '12']);
	});
});

describe('the tab after a list number stops at the hanging indent (#422)', () => {
	// The bullet ends before 384 twips (25.6 px); the custom stops are 200, 340, 500 and 1235 twips.
	it('uses a custom stop only when it comes before the hanging indent', async () => {
		// A bullet of 80 twips, so that it ends at 322 twips as in Word's measurement.
		const bullet: TextMeasurer = {
			widthOf: (text, font) => text.length * font.sizePx * (text === '-' ? 0.3333 : 0.5),
			lineHeightOf: measurer.lineHeightOf,
		};
		const bug = await lines('issue-422-list-tab-past-indent', bullet);
		const control = await lines('issue-422-list-no-custom-tab-control', bullet);
		const start = (line: Line) => words(line).find((word) => word.text.startsWith('Text'))!.x;
		expect(bug).toHaveLength(4);
		const indent = start(control[0]!);
		expect(indent).toBeCloseTo(25.6, 1);
		expect(bug.map(start)).toEqual([
			expect.closeTo(indent, 1),
			expect.closeTo(22.67, 1),
			expect.closeTo(indent, 1),
			expect.closeTo(indent, 1),
		]);
	});
});
