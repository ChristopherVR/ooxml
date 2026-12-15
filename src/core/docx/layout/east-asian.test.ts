import { expect, it } from 'vitest';
import { loadDocx } from '../parse';
import { saveDocx } from '../save';
import { expectParagraph } from '../test-support/access';
import { packProbe } from '../word-spacing-docs';
import { layoutDocumentModel } from './layout';
import { createFakeMeasurer } from './measure';

const run = (text: string, properties = '') =>
	`<w:r><w:rPr><w:sz w:val="24"/>${properties}</w:rPr><w:t>${text}</w:t></w:r>`;

async function linesAfterEdit(...paragraphs: string[]) {
	const body = paragraphs.map((content) => `<w:p>${content}${run('!')}</w:p>`).join('');
	const { model } = await loadDocx(await packProbe(body, undefined, 15, false));
	for (const block of model.blocks) expectParagraph(block).runs.at(-1)!.text = '?';
	const reopened = await loadDocx(await saveDocx(model));
	const result = layoutDocumentModel(reopened.model, createFakeMeasurer());
	return result.pages[0]!.columns[0]!.blocks.map((p) => {
		if (p.kind !== 'paragraph') throw new Error('Expected a paragraph');
		const line = p.lines[0]!;
		expect(line.fragments.at(-1)?.text).toBe('?');
		return line;
	});
}

it('combines across styled runs, keeps the brackets outside the two rows and rotates separate text', async () => {
	const combined = '<w:eastAsianLayout w:id="1" w:combine="1" w:combineBrackets="round"/>';
	const rotated = '<w:eastAsianLayout w:id="2" w:vert="1"/>';
	const [line] = await linesAfterEdit(
		run('AB', combined) + run('CD', '<w:i/>' + combined) + run('XY', rotated),
	);
	const [pair, vertical] = line!.fragments;
	expect(pair!.sourceEnd! - pair!.sourceStart!).toBe(4);
	const blocks = pair!.object!.inlineText!.blocks;
	expect(
		blocks.map((b) => b.kind === 'paragraph' && b.lines[0]!.fragments.map((f) => f.text).join('')),
	).toEqual(['(', 'AB', 'CD', ')']);
	expect(blocks[1]!.yPx).toBeLessThan(blocks[2]!.yPx);
	expect(vertical!.object!.inlineText!.rotation).toBe(270);
	expect(vertical!.sourceEnd! - vertical!.sourceStart!).toBe(2);
});

it('fits adjacent runs with the same id into one width before applying East Asian layout', async () => {
	const fit = '<w:fitText w:val="1080" w:id="3"/><w:eastAsianLayout w:combine="1"/>';
	const [line] = await linesAfterEdit(run('AB', fit) + run('CD', '<w:i/>' + fit));
	const [a, b, end] = line!.fragments;
	expect(a!.text).toBe('AB');
	expect(b!.text).toBe('CD');
	expect(b!.italic).toBe(true);
	expect((end!.xPx - a!.xPx) * 0.75).toBeCloseTo(54);
});

it('reserves room above or below the text for emphasis without changing its advance', async () => {
	const [plain, above, below] = await linesAfterEdit(
		run('ABC'),
		run('ABC', '<w:em w:val="dot"/>'),
		run('ABC', '<w:em w:val="underDot"/>'),
	);
	expect(above!.fragments[0]!.emphasis).toBe('dot');
	expect(below!.fragments[0]!.emphasis).toBe('underDot');
	expect(above!.baselinePx!).toBeGreaterThan(plain!.baselinePx!);
	expect(below!.heightPx - below!.baselinePx!).toBeGreaterThan(
		plain!.heightPx - plain!.baselinePx!,
	);
	for (const line of [above!, below!])
		expect(line.fragments[1]!.xPx).toBeCloseTo(plain!.fragments[1]!.xPx);
});
