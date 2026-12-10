// A new block content control inside or around a block control the document already has (a
// conditional section in a repeating one): saving writes it around the paragraphs, and the source
// `w:sdt` elements stay as they were.
import JSZip from 'jszip';
import { describe, expect, it } from 'vitest';
import type { ContentControl } from './content-control-model';
import type { Paragraph, Table } from './model';
import { loadDocx } from './parse';
import { WORD_NS } from './xml';
import { stripTags } from '../test-support/markup';

const p = (text: string) => `<w:p><w:r><w:t>${text}</w:t></w:r></w:p>`;
const sdt = (tag: string, id: number, content: string) =>
	`<w:sdt><w:sdtPr><w:alias w:val="${tag}"/><w:tag w:val="${tag}"/><w:id w:val="${id}"/></w:sdtPr><w:sdtContent>${content}</w:sdtContent></w:sdt>`;

async function docx(body: string): Promise<Uint8Array> {
	const zip = new JSZip();
	zip.file(
		'word/document.xml',
		`<w:document xmlns:w="${WORD_NS}"><w:body>${body}<w:sectPr/></w:body></w:document>`,
	);
	return zip.generateAsync({ type: 'uint8array' });
}

/** The body as text, with each control written `[tag ...]` and each paragraph `{...}`. */
async function shape(bytes: Uint8Array): Promise<string> {
	const xml = await (await JSZip.loadAsync(bytes)).file('word/document.xml')!.async('string');
	return stripTags(
		xml
			.replace(/<w:sdtPr>.*?<w:tag w:val="([^"]*)"\/>.*?<\/w:sdtPr>/gu, '[$1 ')
			.replace(/<\/w:sdt>/gu, ']')
			.replace(/<w:t(?: [^>]*)?>([^<]*)<\/w:t>/gu, '$1')
			.replace(/<w:p(?: [^>]*)?>/gu, '{')
			.replace(/<\/w:p>/gu, '}')
			.replace(/<w:sectPr\/>/gu, ''),
	);
}

const control = (tag: string, id: string): ContentControl => ({
	id,
	level: 'block',
	kind: 'richText',
	tag,
	alias: tag,
});

/** Gives each paragraph the chain `chains[index]` (tags of the controls, outermost first). */
async function rechain(
	input: Uint8Array,
	chains: (string[] | undefined)[],
	added: ContentControl[],
) {
	const loaded = await loadDocx(input);
	const byTag = new Map(added.map((item) => [item.tag!, item]));
	(loaded.model.blocks as Paragraph[]).forEach((paragraph, index) => {
		for (const item of [paragraph.contentControl, ...(paragraph.outerContentControls ?? [])])
			if (item?.tag) byTag.set(item.tag, item);
		const chain = chains[index]?.map((tag) => byTag.get(tag)!);
		if (!chain) return;
		paragraph.contentControl = chain.at(-1)!;
		paragraph.outerContentControls = chain.slice(0, -1);
	});
	return loaded.save();
}

/** A paragraph the edit adds, in the controls of `chain` (outermost first). */
const added = (text: string, chain: ContentControl[]): Paragraph => ({
	type: 'paragraph',
	id: `added-${text}`,
	runs: [{ text }],
	contentControl: chain.at(-1)!,
	outerContentControls: chain.slice(0, -1),
});

const chainsOf = async (bytes: Uint8Array) =>
	((await loadDocx(bytes)).model.blocks as Paragraph[]).map((paragraph) =>
		[...(paragraph.outerContentControls ?? []), paragraph.contentControl]
			.filter(Boolean)
			.map((item) => item!.tag)
			.join('>'),
	);

describe('new block controls among the ones a document has', () => {
	it('writes a new control inside an existing one, around some of its paragraphs', async () => {
		const input = await docx(sdt('Section', 1, p('One') + p('Two') + p('Three')));
		const saved = await rechain(
			input,
			[undefined, ['Section', 'Condition']],
			[control('Condition', '20')],
		);
		expect(await shape(saved)).toBe('[Section {One}[Condition {Two}]{Three}]');
		expect(await chainsOf(saved)).toEqual(['Section', 'Section>Condition', 'Section']);
	});

	it('writes a new control between an existing one and the one inside it', async () => {
		const input = await docx(sdt('Section', 1, sdt('Part', 2, p('A')) + p('B')) + p('After'));
		const saved = await rechain(
			input,
			[
				['Section', 'Group', 'Part'],
				['Section', 'Group'],
			],
			[control('Group', '20')],
		);
		expect(await shape(saved)).toBe('[Section [Group [Part {A}]{B}]]{After}');
		expect(await chainsOf(saved)).toEqual(['Section>Group>Part', 'Section>Group', '']);
		// The source controls keep their properties.
		const xml = await (await JSZip.loadAsync(saved)).file('word/document.xml')!.async('string');
		expect(xml).toContain('<w:tag w:val="Part"/><w:id w:val="2"/>');
	});

	it('writes one new control around an existing one and a paragraph outside any', async () => {
		const input = await docx(p('Before') + sdt('Part', 2, p('A')) + p('B'));
		const saved = await rechain(
			input,
			[undefined, ['Outer', 'Part'], ['Outer']],
			[control('Outer', '20')],
		);
		expect(await shape(saved)).toBe('{Before}[Outer [Part {A}]{B}]');
		expect(await chainsOf(saved)).toEqual(['', 'Outer>Part', 'Outer']);
	});

	it('writes a new paragraph in a new control at the start of an existing one', async () => {
		const loaded = await loadDocx(
			await docx(p('Before') + sdt('Section', 1, p('One')) + p('After')),
		);
		const blocks = loaded.model.blocks as Paragraph[];
		const section = blocks[1]!.contentControl!;
		blocks.splice(1, 0, added('New', [section, control('Condition', '20')]));
		const saved = await loaded.save();
		expect(await shape(saved)).toBe('{Before}[Section [Condition {New}]{One}]{After}');
		expect(await chainsOf(saved)).toEqual(['', 'Section>Condition', 'Section', '']);
	});

	it('writes new paragraphs in the new control around an existing one', async () => {
		const loaded = await loadDocx(await docx(p('Before') + sdt('Section', 1, p('One')) + p('B')));
		const blocks = loaded.model.blocks as Paragraph[];
		const outer = control('Outer', '20');
		blocks[1]!.outerContentControls = [outer];
		blocks[2]!.contentControl = outer;
		blocks.splice(3, 0, added('Last', [outer]));
		blocks.splice(1, 0, added('First', [outer]));
		const saved = await loaded.save();
		expect(await shape(saved)).toBe('{Before}[Outer {First}[Section {One}]{B}{Last}]');
		expect(await chainsOf(saved)).toEqual(['', 'Outer', 'Outer>Section', 'Outer', 'Outer']);
	});

	it('writes a new control inside an existing one in a table cell', async () => {
		const loaded = await loadDocx(
			await docx(
				`<w:tbl><w:tblGrid><w:gridCol w:w="4000"/></w:tblGrid><w:tr><w:tc>${sdt('Section', 1, p('One') + p('Two'))}</w:tc></w:tr></w:tbl><w:p/>`,
			),
		);
		const cell = (loaded.model.blocks[0] as Table).rows[0]![0]!;
		const two = cell.paragraphs[1]!;
		two.outerContentControls = [two.contentControl!];
		two.contentControl = control('Condition', '20');
		expect(await shape(await loaded.save())).toBe('[Section {One}[Condition {Two}]]');
	});
});
