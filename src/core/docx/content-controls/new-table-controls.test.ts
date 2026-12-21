// The controls around the rows and cell blocks of a table the document did not have when it was
// loaded: every one of them is written, in its order.
import { describe, expect, it } from 'vitest';
import type { Block, Paragraph, Table } from '../model';
import { documentParagraphs } from '../cell-blocks';
import { chainOf } from './chains';
import { editSectionItem, type SectionItemResult } from './section-items';
import {
	cell,
	item,
	paragraph,
	run,
	saveAndReload,
	sdt,
	section,
	table,
	template,
} from './test-fixture';
import { insertRepeatingSection } from './wrap-section';

const p = (text: string) => paragraph(run(text));
const one = (content: string) => sdt(undefined, content, item);
const row = (inner: string) => `<w:tr>${cell(inner)}${cell(p('b'))}</w:tr>`;
const after = p('After');
const newParagraph = (id: string, text: string): Paragraph => ({
	type: 'paragraph',
	id,
	runs: [{ text }],
});
const newTable = (name: string): Table => ({
	type: 'table',
	id: name,
	rows: ['1', '2', '3'].map((line) => [
		{ paragraphs: [newParagraph(`${name}${line}a`, `${name}${line}a`)] },
		{ paragraphs: [newParagraph(`${name}${line}b`, `${name}${line}b`)] },
	]),
});

/** The kind and id of every control around each paragraph's text, table, row and cell levels alike. */
function kinds(blocks: readonly Block[]): Record<string, string[]> {
	const found: Record<string, string[]> = {};
	const walk = (list: readonly Block[], around: string[]) => {
		for (const block of list) {
			const chain = [...around, ...chainOf(block).map(({ kind }) => kind)];
			if (block.type === 'paragraph') {
				const text = block.runs.map((r) => r.text).join('');
				if (text) (found[text] ??= []).push(chain.join(' > '));
			} else
				block.rows.forEach((cells, index) => {
					const inRow = [
						...chain,
						...chainOf(block.rowProperties?.[index]).map(({ kind }) => kind),
					];
					for (const each of cells)
						walk(each.sourceBlocks ?? each.paragraphs, [
							...inRow,
							...(each.contentControl ? [each.contentControl.kind] : []),
						]);
				});
		}
	};
	walk(blocks, []);
	return found;
}
const idOf = (blocks: readonly Block[], text: string) =>
	documentParagraphs(blocks).find((block) => block.runs.some((r) => r.text === text))!.id;
const SECTION = 'repeatingSection > repeatingSectionItem';

/** Saves `blocks` and expects the reloaded document to have the same controls, each once. */
async function kept(loaded: Awaited<ReturnType<typeof template>>, blocks: Block[]) {
	const { xml, model } = await saveAndReload(loaded, { ...loaded.model, blocks });
	expect(kinds(model.blocks)).toEqual(kinds(blocks));
	const ids = [...xml.matchAll(/<w:sdtPr\b.*?<w:id w:val="(-?\d+)"/gs)].map((match) => match[1]);
	expect(new Set(ids).size).toBe(ids.length);
	return { xml, kinds: kinds(blocks) };
}

describe('the controls of a new table', () => {
	it.each([
		['a section of rows', table(sdt('rows', one(row(p('Tea'))) + one(row(p('Milk'))), section))],
		[
			'a section in a cell',
			table(row(sdt('in', one(p('Tea')) + one(p('Milk')), section) + p('t'))),
		],
		[
			'a section of rows in a nested table',
			table(row(table(sdt('rows', one(row(p('Tea'))) + one(row(p('Milk'))), section)) + p('t'))),
		],
	])('are kept when an item with %s is added', async (_name, content) => {
		const loaded = await template(sdt('all', one(p('Name') + content), section) + after);
		const { blocks } = editSectionItem(
			loaded.model,
			loaded.model.blocks,
			idOf(loaded.model.blocks, 'Name'),
			'after',
			{ body: true },
		) as SectionItemResult;
		const { xml, kinds: found } = await kept(loaded, blocks);
		// The new item keeps the first item of the section in it.
		expect(found.Tea).toEqual([`${SECTION} > ${SECTION}`, `${SECTION} > ${SECTION}`]);
		expect(xml.match(/<w15:repeatingSection\b/g)).toHaveLength(3);
	});

	it.each([
		['its rows', 'T1a', 'T2b'],
		['one cell', 'T2a', 'T2a'],
	])('are written when a section is inserted around %s', async (_name, from, to) => {
		const loaded = await template(p('Before') + after);
		const blocks: Block[] = [
			loaded.model.blocks[0]!,
			newTable('T'),
			...loaded.model.blocks.slice(1),
		];
		const next = insertRepeatingSection({ ...loaded.model, blocks }, blocks, from, to) as Block[];
		const { kinds: found } = await kept(loaded, next);
		expect(found[from]).toEqual([SECTION]);
		expect(found.T3a).toEqual(['']);
	});

	it('are written once for each run of rows that shares them', async () => {
		const loaded = await template(p('Before') + after);
		const control = (id: string, kind: 'repeatingSection' | 'repeatingSectionItem') => ({
			id,
			kind,
			level: 'row' as const,
		});
		const outerContentControls = [control('1', 'repeatingSection')];
		const fresh = newTable('T');
		fresh.rowProperties = ['2', '3', '2'].map((id) => ({
			contentControl: control(id, 'repeatingSectionItem'),
			outerContentControls,
		}));
		const { xml } = await kept(loaded, [fresh, ...loaded.model.blocks]);
		expect(xml.match(/<w15:repeatingSection\b/g)).toHaveLength(1);
		expect(xml.match(/<w15:repeatingSectionItem\b/g)).toHaveLength(3);
	});
});
