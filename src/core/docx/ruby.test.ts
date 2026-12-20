import JSZip from 'jszip';
import { history, undo } from 'prosemirror-history';
import { Schema } from 'prosemirror-model';
import { EditorState } from 'prosemirror-state';
import { expect, it } from 'vitest';
import { openPdf } from '../pdf/index';
import { plainText } from './document-stats';
import { layoutDocumentModel } from './layout/layout';
import { createFakeMeasurer } from './layout/measure';
import type { TextRun } from './model';
import { loadDocx } from './parse';
import { exportDocxPdf } from './pdf-export';
import { createEstimatedMeasurer } from './pdf-export/estimated-measurer';
import { editRubyText, rubyRuns } from './ruby';
import { saveDocx } from './save';
import { expectParagraph } from './test-support/access';
import { rubyNodeSpec } from './ui/ruby-schema';
import { appendInlineNode, runToInlineNodes } from './ui/run-adapter';
import { markSpecs } from './ui/schema-marks';
import { packProbe } from './word-spacing-docs';
import { parseXml, textContent } from './xml';

const text = (value: string, size: number, format = '') =>
	`<w:r><w:rPr><w:rFonts w:ascii="Courier New" w:hAnsi="Courier New"/><w:sz w:val="${size}"/>${format}</w:rPr><w:t>${value}</w:t></w:r>`;

async function documentWithRuby(alignment: string, base: string, annotation: string, outer = '') {
	const body = `<w:p>${text('L', 24)}<w:r>${outer}<w:ruby>
		<w:rubyPr><w:rubyAlign w:val="${alignment}"/><w:hps w:val="12"/><w:hpsRaise w:val="24"/>
		<w:hpsBaseText w:val="24"/><w:lid w:val="ja-JP"/></w:rubyPr>
		<w:rt>${annotation}</w:rt><w:rubyBase>${base}</w:rubyBase>
	</w:ruby></w:r>${text('R', 24)}</w:p>`;
	return (await loadDocx(await packProbe(body, undefined, 15, false))).model;
}

it('keeps both tiers together through deletion, undo, adjacent typing and styled text edits', async () => {
	const model = await documentWithRuby(
		'center',
		text('東', 24, '<w:b/>') + text('京', 24, '<w:i/>'),
		text('とう', 12) + text('きょう', 12, '<w:color w:val="AA0011"/>'),
	);
	const p = expectParagraph(model.blocks[0]);
	const schema = new Schema({
		nodes: {
			doc: { content: 'paragraph+' },
			paragraph: { content: 'inline*' },
			text: { group: 'inline' },
			ruby: rubyNodeSpec,
		},
		marks: markSpecs,
	});
	const content = p.runs.flatMap((run) => runToInlineNodes(run, schema));
	const doc = schema.node('doc', null, [schema.node('paragraph', null, content)]);
	let state = EditorState.create({ doc, plugins: [history()] });
	expect(doc.textContent).toBe('L東京R');
	expect(doc.nodeAt(2)?.nodeSize).toBe(1);
	state = state.apply(state.tr.delete(2, 3));
	expect(state.doc.textContent).toBe('LR');
	expect(
		undo(state, (tr) => {
			state = state.apply(tr);
		}),
	).toBe(true);
	expect(state.doc.eq(doc)).toBe(true);
	state = state.apply(state.tr.insertText('!', 3).insertText('?', 2));
	const runs: TextRun[] = [];
	state.doc.firstChild!.forEach((node) => appendInlineNode(runs, node));
	p.runs = runs;
	const guide = runs.find((run) => run.ruby)!;
	guide.ruby = editRubyText(guide.ruby!, { base: '南京', annotation: ' なんきょう' });
	const { model: reopened } = await loadDocx(await saveDocx(model));
	expect(plainText(reopened)).toBe('L?南京!R');
	const ruby = expectParagraph(reopened.blocks[0]).runs.find((run) => run.ruby)!.ruby!;
	expect(ruby).toMatchObject({
		base: '南京',
		annotation: ' なんきょう',
		language: 'ja-JP',
		alignment: 'center',
		baseSizePt: 12,
		sizePt: 6,
		raisePt: 12,
	});
	expect(ruby.sourceXml).toContain('xml:space="preserve"');
	const { operands } = rubyRuns(ruby, 10);
	expect(operands[0]!.runs).toMatchObject([
		{ text: '南', bold: true },
		{ text: '京', italic: true },
	]);
	expect(operands[1]!.runs).toMatchObject([
		{ text: ' なん' },
		{ text: 'きょう', color: '#AA0011' },
	]);
});

it('rejects broken tiers and inconsistent model changes instead of silently dropping data', async () => {
	const model = await documentWithRuby('center', text('ABC', 24), text('abc', 12));
	const run = expectParagraph(model.blocks[0]).runs[1]!;
	const guide = run.ruby!;
	for (const value of ['', 'x\ty', 'x\ny'])
		expect(() => editRubyText(guide, { base: value })).toThrow(/single/);
	run.ruby = { ...guide, annotation: 'edited' };
	await expect(saveDocx(model)).rejects.toThrow(/editRubyText/);
});

it('keeps a field inside an unsupported reading on an unchanged save', async () => {
	const annotation = '<w:fldSimple w:instr="PAGE">' + text('1', 12) + '</w:fldSimple>';
	const model = await documentWithRuby('left', text('base', 24), annotation);
	expect(expectParagraph(model.blocks[0]).runs.some((run) => run.ruby)).toBe(false);
	const zip = await JSZip.loadAsync(await saveDocx(model));
	const xml = parseXml(await zip.file('word/document.xml')!.async('string'));
	const field = xml.getElementsByTagName('w:fldSimple')[0]!;
	expect(field.getAttribute('w:instr')).toBe('PAGE');
	expect(textContent(field)).toBe('1');
});

it('keeps a combining mark with its letter and the next styled run on the opposite edge', async () => {
	const model = await documentWithRuby(
		'distributeLetter',
		text('ABCD', 24),
		text('e\u0301', 12) + text('f', 12, '<w:i/>'),
	);
	const p = layoutDocumentModel(model, createFakeMeasurer()).pages[0]!.columns[0]!.blocks[0]!;
	if (p.kind !== 'paragraph') throw new Error('Expected a paragraph');
	const guide = p.lines[0]!.fragments.find((f) => f.object)!.object!;
	const rt = guide.inlineText!.blocks[1]!;
	if (rt.kind !== 'paragraph') throw new Error('Expected a reading');
	const parts = rt.lines[0]!.fragments;
	expect(parts).toMatchObject([
		{ text: 'e\u0301', xPx: 0 },
		{ text: 'f', italic: true },
	]);
	expect(parts[1]!.xPx + parts[1]!.widthPx).toBeCloseTo(guide.widthPx);
});

// Word 16.0.20625, compatibility mode 15, Courier New at 12/6 pt. The fake
// measurer has Courier's 0.6 em advance. Offsets are points from the guide's left edge.
it.each([
	['center', 'ABCD', 'abc', 1, [9]],
	['left', 'ABCD', 'abc', 1, [0]],
	['right', 'ABCD', 'abc', 1, [18]],
	['distributeLetter', 'ABCD', 'abc', 1, [0, 12.6, 25.2]],
	['distributeSpace', 'ABCD', 'abc', 1, [3, 12.6, 22.2]],
	['distributeLetter', 'AB', 'abcdefgh', 0, [0, 21.6]],
	['distributeSpace', 'AB', 'abcdefgh', 0, [3.6, 18]],
	['distributeLetter', 'ABCD', 'a', 1, [12.6]],
	['distributeSpace', 'ABCD', 'a', 1, [12.6]],
] as const)(
	'matches Word ruby positions for %s with %s / %s',
	async (alignment, base, rt, index, expected) => {
		const model = await documentWithRuby(alignment, text(base, 24), text(rt, 12));
		const layout = layoutDocumentModel(model, createFakeMeasurer());
		const p = layout.pages[0]!.columns[0]!.blocks[0]!;
		if (p.kind !== 'paragraph') throw new Error('Expected a paragraph');
		const atom = p.lines[0]!.fragments.find((f) => f.object)!;
		expect(atom.sourceEnd! - atom.sourceStart!).toBe(1);
		expect(atom.widthPx * 0.75).toBeCloseTo(28.8);
		const tiers = atom.object!.inlineText!.blocks.map((block) => {
			if (block.kind !== 'paragraph') throw new Error('Expected a tier');
			const line = block.lines[0]!;
			return {
				baseline: (block.yPx + line.baselinePx!) * 0.75,
				offsets: line.fragments.map((f) => ((block.xPx ?? 0) + f.xPx) * 0.75),
			};
		});
		expect(tiers[0]!.baseline - tiers[1]!.baseline).toBeCloseTo(12);
		const actual = tiers[index]!.offsets;
		expect(actual).toHaveLength(expected.length);
		expected.forEach((x, at) => expect(actual[at]).toBeCloseTo(x));
	},
);

it('exports the distributed guide above its base in PDF', async () => {
	const model = await documentWithRuby('distributeSpace', text('ABCD', 24), text('abc', 12));
	const { bytes, report } = await exportDocxPdf(model, { measurer: createFakeMeasurer() });
	expect(report.omitted).toEqual([]);
	const { spans } = await (await openPdf(bytes)).page(0);
	const base = spans.find((span) => span.text === 'ABCD')!;
	for (const [i, ch] of [...'abc'].entries()) {
		const span = spans.find((s) => s.text === ch)!;
		expect(span.x - base.x).toBeCloseTo(3 + 9.6 * i, 1);
		expect(base.y - span.y).toBeCloseTo(12, 1);
	}
});

// Word 16.0.20625, compatibility mode 15. The outer run is 11 pt, base 12 pt, reading
// 6 pt. Each offset is measured from the first base character's origin in the PDF.
it.each([
	['MS Mincho', '本', 'あああ', 18.96, 12.0, -8.16],
	['Yu Mincho', '東京', 'とうきょう', 32.04, 24.24, -13.92],
	['Microsoft JhengHei', '學', 'ㄒㄩㄝˊ', 21.48, 13.32, -7.92],
	['MingLiU', '學', 'ㄒㄩㄝˇ', 18.96, 12.0, -7.8],
] as const)(
	'stacks a rightVertical reading to the right in %s',
	async (family, base, rt, width, x, y) => {
		const tier = (value: string, size: number) =>
			text(value, size).replace('w:ascii=', `w:eastAsia="${family}" w:ascii=`);
		const model = await documentWithRuby('rightVertical', tier(base, 24), tier(rt, 12));
		const result = layoutDocumentModel(model, createEstimatedMeasurer());
		const p = result.pages[0]!.columns[0]!.blocks[0]!;
		if (p.kind !== 'paragraph') throw new Error('Expected a paragraph');
		const atom = p.lines[0]!.fragments.find((f) => f.object)!;
		expect(atom.sourceEnd! - atom.sourceStart!).toBe(1);
		expect(Math.abs(atom.widthPx * 0.75 - width)).toBeLessThan(0.2);
		const tiers = atom.object!.inlineText!.blocks.map((block) => {
			if (block.kind !== 'paragraph') throw new Error('Expected a tier');
			return {
				text: block.lines[0]!.fragments.map((f) => f.text).join(''),
				x: (block.xPx ?? 0) * 0.75,
				y: (block.yPx + block.lines[0]!.baselinePx!) * 0.75,
			};
		});
		const [main, ...reading] = tiers;
		expect(main?.text).toBe(base);
		expect(reading.map((item) => item.text)).toEqual([...rt]);
		expect(Math.abs(reading[0]!.x - x)).toBeLessThan(0.4);
		expect(Math.abs(reading[0]!.y - main!.y - y)).toBeLessThan(0.8);
		for (const [index, item] of reading.entries()) {
			if (item.text === 'ˊ' || item.text === 'ˇ') {
				expect(item.x).toBeGreaterThan(reading[0]!.x);
				expect(item.y).toBeLessThan(reading[index - 1]!.y);
			} else {
				expect(item.x).toBeCloseTo(reading[0]!.x);
				expect(item.y - reading[0]!.y).toBeCloseTo(6 * index);
			}
		}
	},
);

it('turns the neutral Bopomofo dot in its own cell and keeps the following letter upright', async () => {
	const model = await documentWithRuby(
		'rightVertical',
		text('字', 24),
		text('˙', 12) + text('ㄓ', 12),
	);
	const result = layoutDocumentModel(model, createEstimatedMeasurer());
	const p = result.pages[0]!.columns[0]!.blocks[0]!;
	if (p.kind !== 'paragraph') throw new Error('Expected a paragraph');
	const [base, dot, letter] = p.lines[0]!.fragments.find((f) => f.object)!.object!.inlineText!
		.blocks;
	if (dot?.kind !== 'paragraph' || letter?.kind !== 'paragraph')
		throw new Error('Expected two reading cells');
	const inline = dot.lines[0]!.fragments[0]!.object?.inlineText;
	expect(inline?.rotation).toBe(90);
	expect(inline?.heightPx).toBeCloseTo(8);
	expect(letter.lines[0]!.fragments[0]!.text).toBe('ㄓ');
	expect(letter.yPx).toBeGreaterThan(dot.yPx);
	expect(letter.xPx).toBeGreaterThan(base?.xPx ?? 0);
});

it.each([
	[11, 31.44],
	[16, 29.4],
])('turns Latin readings clockwise with a %i pt outer run', async (outer, width) => {
	const model = await documentWithRuby(
		'rightVertical',
		text('ABCD', 24),
		text('abc', 12),
		`<w:rPr><w:sz w:val="${2 * outer}"/></w:rPr>`,
	);
	const { bytes, report } = await exportDocxPdf(model, { measurer: createEstimatedMeasurer() });
	expect(report.omitted).toEqual([]);
	const { spans } = await (await openPdf(bytes)).page(0);
	const base = spans.find((span) => span.text === 'ABCD')!;
	const reading = spans.find((span) => span.text === 'abc')!;
	const following = spans.find((span) => span.text === 'R')!;
	expect(base.angle).toBeCloseTo(0);
	expect(reading.angle).toBeCloseTo(-Math.PI / 2);
	expect(Math.abs(following.x - base.x - width)).toBeLessThan(0.2);
	expect(Math.abs(reading.x - base.x - (width - 5.28))).toBeLessThan(0.35);
	expect(Math.abs(reading.y - base.y + 8.52)).toBeLessThan(0.2);
});
