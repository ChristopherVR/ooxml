import JSZip from 'jszip';
import { describe, expect, it } from 'vitest';
import type { SnapshotMergeResult } from '../opc/merge-snapshots';
import type { MergeOverlap, MergeSide } from '../text/merge-overlap';
import { NS } from '../xml/namespaces';
import { mergeDocxSnapshots } from './merge-snapshots';

const W14 = 'http://schemas.microsoft.com/office/word/2010/wordml';
const roots = `xmlns:w="${NS.w}" xmlns:w14="${W14}" xmlns:r="${NS.r}" xmlns:mc="${NS.mc}"`;
const run = (text: string, properties = '') =>
	`<w:r>${properties && `<w:rPr>${properties}</w:rPr>`}<w:t>${text}</w:t></w:r>`;
const p = (id: string, text: string, properties = '') =>
	`<w:p${id && ` w14:paraId="${id}"`}>${run(text, properties)}</w:p>`;
const plain = (...texts: string[]) => texts.map((text) => p('', text)).join('');

async function docx(body: string, parts: Record<string, string | Uint8Array> = {}) {
	const zip = new JSZip();
	zip.file(
		'[Content_Types].xml',
		`<Types xmlns="${NS.contentTypes}"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Default Extension="bin" ContentType="application/octet-stream"/><Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/></Types>`,
	);
	zip.file(
		'_rels/.rels',
		`<Relationships xmlns="${NS.rels}"><Relationship Id="rId1" Type="${NS.r}/officeDocument" Target="word/document.xml"/></Relationships>`,
	);
	zip.file(
		'word/document.xml',
		`<w:document ${roots}><w:body>${body}<w:sectPr/></w:body></w:document>`,
	);
	for (const [name, content] of Object.entries(parts)) zip.file(name, content);
	return zip.generateAsync({ type: 'uint8array' });
}
type Files = readonly [Uint8Array, Uint8Array, Uint8Array];
function overlapsOf(result: SnapshotMergeResult): readonly MergeOverlap[] {
	if (result.status !== 'unresolved') throw new Error('Expected overlaps');
	expect(result.overlaps, result.issues.join('\n')).toBeDefined();
	return result.overlaps!;
}
const choose = async (files: Files, ...sides: MergeSide[]) => {
	const overlaps = overlapsOf(await mergeDocxSnapshots(...files));
	expect(overlaps).toHaveLength(sides.length);
	return mergeDocxSnapshots(...files, {
		choices: Object.fromEntries(overlaps.map(({ id }, at) => [id, sides[at]!])),
	});
};
/** Takes one version at every overlap that is shown, also at those shown after that. */
async function settle(files: Files, side: MergeSide) {
	const choices: Record<string, MergeSide> = {};
	for (let round = 0; round < 5; round++) {
		const result = await mergeDocxSnapshots(...files, { choices });
		if (result.status === 'merged') return result;
		for (const { id } of overlapsOf(result)) choices[id] = side;
	}
	throw new Error('Never settled');
}
async function xmlOf(result: SnapshotMergeResult) {
	if (result.status !== 'merged') throw new Error(result.issues.join('\n'));
	const zip = await JSZip.loadAsync(result.bytes);
	return zip.file('word/document.xml')!.async('string');
}
const textsOf = async (bytes: Uint8Array) => texts(await xmlOf({ status: 'merged', bytes }));
const texts = (xml: string) => [...xml.matchAll(/<w:t>([^<]*)/gu)].map(([, text]) => text);

describe('choosing a version for each overlap of a Word file', () => {
	it('names both changes of one paragraph and applies each choice with the other changes', async () => {
		const files: Files = [
			await docx(p('1', 'First') + p('2', 'Second') + p('3', 'Third')),
			await docx(p('1', 'Mine one') + p('2', 'Second mine') + p('3', 'Mine three')),
			await docx(p('1', 'Theirs one') + p('2', 'Second') + p('3', 'Theirs three')),
		];
		const overlaps = overlapsOf(await mergeDocxSnapshots(...files));
		expect(overlaps).toMatchObject([
			{
				kind: 'edited',
				part: 'word/document.xml',
				where: 'Paragraph 1',
				base: { text: 'First' },
				mine: { text: 'Mine one' },
				theirs: { text: 'Theirs one' },
			},
			{ where: 'Paragraph 3', place: [{ kind: 'paragraph', number: 3 }] },
		]);
		expect(texts(await xmlOf(await choose(files, 'mine', 'theirs')))).toEqual([
			'Mine one',
			'Second mine',
			'Theirs three',
		]);
	});

	it('changes nothing until every overlap has a choice, and ignores unknown ones', async () => {
		const files: Files = [
			await docx(p('1', 'First') + p('2', 'Second')),
			await docx(p('1', 'Mine one') + p('2', 'Mine two')),
			await docx(p('1', 'Theirs one') + p('2', 'Theirs two')),
		];
		const [first, second] = overlapsOf(await mergeDocxSnapshots(...files));
		const partly = await mergeDocxSnapshots(...files, {
			choices: { [first!.id]: 'mine', other: 'theirs' },
		});
		expect(overlapsOf(partly).map(({ id }) => id)).toEqual([first!.id, second!.id]);
		const invalid = { [first!.id]: 'mine', [second!.id]: 'both' } as unknown as Record<
			string,
			MergeSide
		>;
		expect((await mergeDocxSnapshots(...files, { choices: invalid })).status).toBe('unresolved');
	});

	it('keeps the id of an overlap while its three versions stay the same', async () => {
		const base = await docx(p('1', 'First') + p('2', 'Second') + p('3', 'Third'));
		const local = await docx(p('1', 'Mine one') + p('2', 'Mine two') + p('3', 'Third'));
		const theirs = (two: string, three: string) =>
			docx(p('1', 'Theirs one') + p('2', two) + p('3', three));
		const before = overlapsOf(
			await mergeDocxSnapshots(base, local, await theirs('Theirs two', 'Third')),
		);
		const after = overlapsOf(
			await mergeDocxSnapshots(base, local, await theirs('Newer two', 'More')),
		);
		expect(after[0]!.id).toBe(before[0]!.id);
		expect(after[1]!.id).not.toBe(before[1]!.id);
	});

	it.each([
		['mine', ['Second']],
		['theirs', ['First edited', 'Second']],
	] as const)('keeps or removes what only one version changed: %s', async (side, expected) => {
		const files: Files = [
			await docx(p('1', 'First') + p('2', 'Second')),
			await docx(p('2', 'Second')),
			await docx(p('1', 'First edited') + p('2', 'Second')),
		];
		const [overlap] = overlapsOf(await mergeDocxSnapshots(...files));
		expect(overlap).toMatchObject({ kind: 'removed', where: 'Paragraph 1', mine: null });
		expect(texts(await xmlOf(await choose(files, side)))).toEqual(expected);
	});

	it.each([
		['mine', ['One', 'mine a', 'mine b', 'Two']],
		['theirs', ['One', 'theirs', 'Two']],
	] as const)('asks which additions at one place to take: %s', async (side, expected) => {
		const files: Files = [
			await docx(plain('One', 'Two')),
			await docx(plain('One', 'mine a', 'mine b', 'Two')),
			await docx(plain('One', 'theirs', 'Two')),
		];
		const [overlap] = overlapsOf(await mergeDocxSnapshots(...files));
		expect(overlap).toMatchObject({
			kind: 'added',
			base: null,
			mine: { text: 'mine a\nmine b' },
			theirs: { text: 'theirs' },
		});
		expect(texts(await xmlOf(await choose(files, side)))).toEqual(expected);
	});

	it('shows the formatting in which versions with the same text differ', async () => {
		const files: Files = [
			await docx(p('1', 'Same', '<w:color w:val="000000"/>')),
			await docx(p('1', 'Same', '<w:color w:val="FF0000"/>')),
			await docx(p('1', 'Same', '<w:color w:val="00FF00"/>')),
		];
		const [overlap] = overlapsOf(await mergeDocxSnapshots(...files));
		expect(overlap!.mine).toEqual({ text: 'Same', details: ['rPr/color: FF0000'] });
		expect(overlap!.theirs!.details).toEqual(['rPr/color: 00FF00']);
		expect(await xmlOf(await choose(files, 'theirs'))).toContain('00FF00');
	});

	it('bounds a long preview around the first difference and says that it is cut', async () => {
		const long = 'word '.repeat(400);
		const files: Files = [
			await docx(p('1', `${long}base ${long}`)),
			await docx(p('1', `${long}mine ${long}`)),
			await docx(p('1', `${long}theirs ${long}`)),
		];
		const { mine } = overlapsOf(await mergeDocxSnapshots(...files))[0]!;
		expect(mine!.text.length).toBeLessThan(310);
		expect(mine!.text).toContain('mine');
		expect(mine!.truncated).toBe(true);
	});

	it('offers a part it cannot read next to the paragraphs', async () => {
		const changed = async (text: string, byte: number) =>
			docx(p('1', text), { 'word/media/opaque.bin': new Uint8Array([byte]) });
		const files: Files = [
			await changed('First', 0),
			await changed('Mine', 1),
			await changed('Theirs', 2),
		];
		expect(overlapsOf(await mergeDocxSnapshots(...files)).map(({ where }) => where)).toEqual([
			'Paragraph 1',
			'Picture opaque.bin',
		]);
		const result = await choose(files, 'mine', 'theirs');
		expect(texts(await xmlOf(result))).toEqual(['Mine']);
		const zip = await JSZip.loadAsync(result.status === 'merged' ? result.bytes : '');
		expect(await zip.file('word/media/opaque.bin')!.async('array')).toEqual([2]);
	});

	it('offers a paragraph that one version moved with the place it moved to', async () => {
		const base = await docx(plain('Moved text here', 'Two', 'Three'));
		const moved = await docx(plain('Two', 'Three', 'Moved text here'));
		const reworded = await docx(plain('Two', 'Three', 'Moved text there'));
		const edited = await docx(plain('Moved text here edited', 'Two', 'Three'));
		for (const files of [
			[base, moved, edited],
			[base, edited, moved],
			[base, reworded, edited],
		] as const) {
			expect(overlapsOf(await mergeDocxSnapshots(...files))).toHaveLength(1);
			for (const side of ['mine', 'theirs'] as const)
				expect(texts(await xmlOf(await settle(files, side)))).toEqual(
					await textsOf(files[side === 'mine' ? 1 : 2]),
				);
		}
	});

	it('takes a paragraph whose runs cannot be matched whole from one version', async () => {
		const files: Files = [
			await docx(p('1', 'Original')),
			await docx(`<w:p w14:paraId="1">${run('Ori')}${run('ginal', '<w:b/>')}</w:p>`),
			await docx(p('1', 'Original remote')),
		];
		expect(texts(await xmlOf(await choose(files, 'mine')))).toEqual(['Ori', 'ginal']);
		expect(texts(await xmlOf(await choose(files, 'theirs')))).toEqual(['Original remote']);
	});

	it('names the text of alternate content once, with the paragraph around it', async () => {
		const box = (text: string) => `<w:pict><w:txbxContent>${p('9', text)}</w:txbxContent></w:pict>`;
		const body = (text: string) =>
			`<w:p w14:paraId="1"><w:r><mc:AlternateContent><mc:Choice Requires="wps">${box(text)}</mc:Choice><mc:Fallback>${box(text)}</mc:Fallback></mc:AlternateContent></w:r></w:p>`;
		const files: Files = [
			await docx(body('Old')),
			await docx(body('Mine')),
			await docx(body('Theirs')),
		];
		expect(texts(await xmlOf(await choose(files, 'mine')))).toEqual(['Mine', 'Mine']);
	});

	it('keeps the footnote that a chosen text names although the other version removed it', async () => {
		const note = (id: number, text: string) =>
			`<w:footnote w:id="${id}">${p(`F${id}`, text)}</w:footnote>`;
		const parts = (...notes: string[]) => ({
			'word/footnotes.xml': `<w:footnotes ${roots}>${notes.join('')}</w:footnotes>`,
		});
		const noted = (text: string) =>
			`<w:p w14:paraId="1">${run(text)}<w:r><w:footnoteReference w:id="2"/></w:r></w:p>`;
		const files: Files = [
			await docx(noted('Text'), parts(note(1, 'one'), note(2, 'two'))),
			await docx(noted('Mine'), parts(note(1, 'one'), note(2, 'two'))),
			await docx(p('1', 'Theirs'), parts(note(1, 'one'))),
		];
		expect(texts(await xmlOf(await choose(files, 'theirs')))).toEqual(['Theirs']);
		// The kept text brings its footnote back.
		const kept = await choose(files, 'mine');
		expect(texts(await xmlOf(kept))).toEqual(['Mine']);
		const zip = await JSZip.loadAsync(kept.status === 'merged' ? kept.bytes : '');
		expect(texts(await zip.file('word/footnotes.xml')!.async('string'))).toEqual(['one', 'two']);
	});

	it('names changes of a style, a header and a table by their place', async () => {
		const parts = (size: string, header: string) => ({
			'word/styles.xml': `<w:styles ${roots}><w:style w:styleId="H1"><w:name w:val="heading 1"/><w:rPr><w:sz w:val="${size}"/></w:rPr></w:style></w:styles>`,
			'word/header1.xml': `<w:hdr ${roots}>${p('8', header)}</w:hdr>`,
		});
		const table = (fill: string) =>
			`<w:tbl><w:tr><w:tc><w:tcPr><w:shd w:fill="${fill}"/></w:tcPr>${p('7', 'Cell')}</w:tc></w:tr></w:tbl>${p('6', 'End')}`;
		const files: Files = [
			await docx(table('111111'), parts('20', 'Head')),
			await docx(table('222222'), parts('22', 'Mine')),
			await docx(table('333333'), parts('24', 'Theirs')),
		];
		expect(overlapsOf(await mergeDocxSnapshots(...files)).map(({ where }) => where)).toEqual([
			'Table 1, row 1, column 1, formatting',
			'Header 1, paragraph 1',
			'Style heading 1',
		]);
		expect(await xmlOf(await choose(files, 'theirs', 'mine', 'mine'))).toContain('333333');
	});

	it.each([
		[
			'split in two',
			p('1', 'Alpha beta Budget approved yesterday') + p('3', 'End'),
			p('1', 'Alpha beta') + p('2', 'Budget approved yesterday') + p('3', 'End'),
			p('1', 'Alpha beta Budget rejected yesterday') + p('3', 'End'),
		],
		[
			'joined with the next one',
			p('1', 'Alpha beta gamma') + p('2', 'Budget approved') + p('3', 'End'),
			p('1', 'Alpha beta changed over many other words here Budget approved') + p('3', 'End'),
			p('1', 'Alpha beta delta') + p('2', 'Budget approved') + p('3', 'End'),
		],
	])('offers a paragraph that one version %s', async (_what, base, local, remote) => {
		const [first, mine, theirs] = await Promise.all([docx(base), docx(local), docx(remote)]);
		for (const files of [
			[first, mine, theirs],
			[first, theirs, mine],
		] as const) {
			const overlaps = overlapsOf(await mergeDocxSnapshots(...files));
			expect(overlaps).toHaveLength(1);
			expect(overlaps[0]!.where).toMatch(/^Paragraph 1/u);
			for (const side of ['mine', 'theirs'] as const)
				expect(texts(await xmlOf(await settle(files, side)))).toEqual(
					await textsOf(files[side === 'mine' ? 1 : 2]),
				);
		}
	});

	it('lists the overlaps of every part again while one of them has no choice', async () => {
		const parts = (text: string) => ({
			'word/header1.xml': `<w:hdr ${roots}>${p('8', text)}</w:hdr>`,
		});
		const files: Files = [
			await docx(p('1', 'First'), parts('Head')),
			await docx(p('1', 'Mine'), parts('Mine too')),
			await docx(p('1', 'Theirs'), parts('Theirs too')),
		];
		const overlaps = overlapsOf(await mergeDocxSnapshots(...files));
		expect(overlaps).toHaveLength(2);
		for (const { id } of overlaps)
			expect(overlapsOf(await mergeDocxSnapshots(...files, { choices: { [id]: 'mine' } }))).toEqual(
				overlaps,
			);
	});

	it('keeps a style that a header of the other version uses', async () => {
		const parts = (style: string, header: string) => ({
			'word/styles.xml': `<w:styles ${roots}>${style}</w:styles>`,
			'word/header1.xml': `<w:hdr ${roots}><w:p w14:paraId="8">${header}${run('Head')}</w:p></w:hdr>`,
		});
		const style = (size: number) =>
			`<w:style w:styleId="Big"><w:name w:val="Big"/><w:rPr><w:sz w:val="${size}"/></w:rPr></w:style>`;
		const files: Files = [
			await docx(p('1', 'Text'), parts(style(20), '')),
			await docx(p('1', 'Text'), parts('', '')),
			await docx(p('1', 'Text'), parts(style(30), '<w:pPr><w:pStyle w:val="Big"/></w:pPr>')),
		];
		// Nothing overlaps in what a reader sees: the style that the header needs stays, as edited.
		const result = await mergeDocxSnapshots(...files);
		const zip = await JSZip.loadAsync(result.status === 'merged' ? result.bytes : '');
		expect(await zip.file('word/styles.xml')!.async('string')).toContain('w:val="30"');
		expect(await zip.file('word/header1.xml')!.async('string')).toContain('w:val="Big"');
	});

	it('groups more overlaps than anyone would go through', async () => {
		const names = Array.from({ length: 501 }, (_, i) => i);
		const body = (name: string) => names.map((i) => p(`A${i}`, `${name}${i}`)).join('');
		const files: Files = [
			await docx(body('base')),
			await docx(body('mine')),
			await docx(body('theirs')),
		];
		const overlaps = overlapsOf(await mergeDocxSnapshots(...files));
		expect(overlaps.length).toBeLessThan(120);
		expect(overlaps[0]!.where).toBe('Paragraph 1 to 6');
		const choices = Object.fromEntries(
			overlaps.map(({ id }, at): [string, MergeSide] => [id, at ? 'theirs' : 'mine']),
		);
		expect(texts(await xmlOf(await mergeDocxSnapshots(...files, { choices })))).toEqual(
			names.map((i) => `${i < 6 ? 'mine' : 'theirs'}${i}`),
		);
	});

	it('names the paragraph of a content control that both filled in', async () => {
		const body = (name: string) =>
			`${plain('First')}<w:p>${run('Name: ')}<w:sdt><w:sdtContent>${run(name)}</w:sdtContent></w:sdt></w:p>`;
		const files = [await docx(body('here')), await docx(body('Ann')), await docx(body('Bo'))];
		const overlaps = overlapsOf(await mergeDocxSnapshots(files[0]!, files[1]!, files[2]!));
		expect(overlaps.map(({ where }) => where)).toEqual(['Paragraph 2']);
	});
});
