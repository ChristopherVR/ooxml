import { expect, it } from 'vitest';
import { loadDocx } from './index';
import { adaptDocumentModel } from './layout/index';
import { listNumberDecoration } from './numbering-marker-run';
import { numPr, para, wordPackage } from './test-support/styles-numbering-fixture';

it('takes strike, caps and highlight from the mark, underline only from the level (Word 16)', () => {
	expect(
		listNumberDecoration({ strike: true, caps: true, highlight: 'yellow' }, undefined),
	).toEqual({ strike: true, caps: true, highlight: 'yellow' });
	expect(listNumberDecoration({ caps: true }, { underline: true, caps: false })).toEqual({
		underline: true,
	});
});

/** A list whose level and paragraph marks carry the given run properties. */
async function labelRuns(level: string, marks: string[]) {
	const numbering =
		`<w:abstractNum w:abstractNumId="0"><w:lvl w:ilvl="0"><w:start w:val="1"/><w:numFmt w:val="lowerLetter"/><w:lvlText w:val="%1x."/><w:lvlJc w:val="left"/>` +
		`<w:pPr><w:ind w:left="720" w:hanging="360"/></w:pPr>${level ? `<w:rPr>${level}</w:rPr>` : ''}</w:lvl></w:abstractNum>` +
		'<w:num w:numId="1"><w:abstractNumId w:val="0"/></w:num>';
	const body = marks.map((mark) => para('Text', `${numPr(1)}<w:rPr>${mark}</w:rPr>`)).join('');
	const { model } = await loadDocx(await wordPackage({ body, numbering }));
	return adaptDocumentModel(model).sections[0]!.blocks.map((block) =>
		block.kind === 'paragraph' ? block.runs[0]! : undefined,
	);
}

it('decorates the list number as Word 16 draws it', async () => {
	const [underline, strike, caps, smallCaps, highlight] = await labelRuns('', [
		'<w:u w:val="single"/>',
		'<w:strike/>',
		'<w:caps/>',
		'<w:smallCaps/>',
		'<w:highlight w:val="yellow"/>',
	]);
	expect(underline).not.toHaveProperty('underline');
	expect(strike).toMatchObject({ text: 'bx.\t', strike: true });
	expect(caps).toMatchObject({ text: 'CX.\t' });
	expect(smallCaps).toMatchObject({ text: 'dx.\t' });
	expect(highlight).toMatchObject({ background: '#ffff00' });
	const [levelUnderline] = await labelRuns('<w:u w:val="single"/>', ['<w:u w:val="none"/>']);
	expect(levelUnderline).toMatchObject({ underline: true });
});

it('draws the paragraph mark text effects on the number', async () => {
	const [outline] = await labelRuns('', ['<w:outline/>']);
	expect(outline).toMatchObject({ textEffects: { outline: true } });
});
