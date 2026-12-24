import { describe, expect, it } from 'vitest';
import { cell, paragraph, run, table, template } from './content-controls/test-fixture';
import { forEachBlock, renameBlocks } from './block-names';
import { openZip } from '../opc/zip-limits';

const field = (id: string) =>
	`<w:fldSimple w:instr="${id}"><w:r><w:t>result</w:t></w:r></w:fldSimple>`;
const body = () =>
	paragraph(run('One')) +
	paragraph(run('Page ') + field('PAGE')) +
	table(
		`<w:tr>${cell(paragraph(run('A')))}${cell(
			paragraph(run('B')) +
				table(`<w:tr>${cell(paragraph(run('n1')))}${cell(paragraph(run('n2')))}</w:tr>`) +
				paragraph(run('after')),
		)}</w:tr>`,
	) +
	`<w:p><w:pPr><w:sectPr><w:pgSz w:w="12240" w:h="15840"/></w:sectPr></w:pPr></w:p>` +
	paragraph(run('Last'));

const documentXml = async (bytes: Uint8Array) =>
	(await openZip(bytes)).file('word/document.xml')!.async('string');

describe('renameBlocks', () => {
	it('gives every block another id, and still saves each to its place in the file', async () => {
		const plain = await template(body());
		const named = await template(body());
		const names = new Map<string, string>();
		// The paragraphs of a cell with a nested table are in the model twice.
		forEachBlock(named.model.blocks, ({ id }) => {
			if (!names.has(id)) names.set(id, `x-${names.size}`);
		});
		renameBlocks(named.model, names);

		const ids: string[] = [];
		forEachBlock(named.model.blocks, ({ id }) => ids.push(id));
		expect(ids.every((id) => id.startsWith('x-'))).toBe(true);
		const second = named.model.blocks[1]!;
		expect(
			second.type === 'paragraph' && second.runs.flatMap((r) => r.fieldInstanceId ?? []),
		).toEqual(expect.arrayContaining([`${second.id}:simple-field-0`]));
		expect(named.model.sections?.[0]?.endsAtBlockId).toBe(named.model.blocks[3]!.id);

		// Without an edit a save gives the file as it was.
		expect(await named.save(named.model)).toEqual(await plain.save(plain.model));

		// With one it is the same file as without other ids.
		const edited = [plain, named].map(({ model }) => {
			const next = structuredClone(model);
			const first = next.blocks[0]!;
			if (first.type === 'paragraph') first.runs[0]!.text = 'Changed';
			const [inner] =
				next.blocks[2]!.type === 'table' ? next.blocks[2]!.rows[0]![1]!.paragraphs : [];
			inner!.runs[0]!.text = 'cell';
			next.blocks.splice(4, 0, { type: 'paragraph', id: 'mine', runs: [{ text: 'New' }] });
			return next;
		});
		const [a, b] = [await plain.save(edited[0]!), await named.save(edited[1]!)];
		const xml = await documentXml(b);
		expect(xml).toBe(await documentXml(a));
		for (const text of ['Changed', 'cell', 'New', 'n1', 'after']) expect(xml).toContain(text);
	});

	it('can exchange the ids of two blocks', async () => {
		const { model, save } = await template(paragraph(run('One')) + paragraph(run('Two')));
		const [one, two] = model.blocks.map(({ id }) => id);
		renameBlocks(model, new Map([[one!, two!], [two!, one!]])); // prettier-ignore
		expect(model.blocks.map(({ id }) => id)).toEqual([two, one]);
		const next = structuredClone(model);
		next.blocks = next.blocks.filter(({ id }) => id === one);
		const xml = await documentXml(await save(next));
		expect(xml).toContain('Two');
		expect(xml).not.toContain('One');
	});
});
