// Repeating items put in another order keep who may edit them: every order of three items, with an
// editable range around any of them, its markers between the items or in their paragraphs.
import { describe, expect, it } from 'vitest';
import { documentParagraphs } from './cell-blocks';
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
} from './content-controls/test-fixture';
import type { Block, Paragraph, Table } from './model';

const NAMES = ['Ada', 'Bob', 'Cyd'];
const ORDERS = [
	[0, 1, 2],
	[0, 2, 1],
	[1, 0, 2],
	[1, 2, 0],
	[2, 0, 1],
	[2, 1, 0],
];
const start = '<w:permStart w:id="4" w:edGrp="everyone"/>';
const end = '<w:permEnd w:id="4"/>';

/** The text each paragraph lets everyone edit, by the paragraph's text. */
const editable = (blocks: readonly Block[]) =>
	Object.fromEntries(
		documentParagraphs(blocks).map(({ runs, permissions }) => {
			const text = runs.map((each) => each.text).join('');
			return [
				text,
				(permissions ?? []).flatMap(({ from, to }) => (from < to ? [text.slice(from, to)] : [])),
			];
		}),
	);

function items(
	first: number,
	last: number,
	startInline: boolean,
	endInline: boolean,
	rows: boolean,
) {
	const each = NAMES.map((name, index) => {
		const text = paragraph(
			(index === first && startInline ? start : '') +
				run(name) +
				(index === last && endInline ? end : ''),
		);
		const content = rows ? `<w:tr>${cell(text)}${cell(paragraph(run(`${name} b`)))}</w:tr>` : text;
		return (
			(index === first && !startInline ? start : '') +
			sdt(undefined, content, item) +
			(index === last && !endInline ? end : '')
		);
	});
	const all = sdt(undefined, each.join(''), section);
	return (rows ? table(all) : all) + paragraph(run('After'));
}

describe('an editable range around repeating items', () => {
	for (const rows of [false, true])
		for (const [first, last] of [
			[0, 0],
			[1, 1],
			[2, 2],
			[0, 1],
			[1, 2],
			[0, 2],
		] as const)
			for (const [startInline, endInline] of [
				[false, false],
				[true, false],
				[false, true],
				[true, true],
			] as const)
				it(`${NAMES[first]} to ${NAMES[last]} (${rows ? 'rows' : 'paragraphs'}, start ${startInline ? 'in' : 'before'}, end ${endInline ? 'in' : 'after'}) follows them`, async () => {
					const loaded = await template(items(first, last, startInline, endInline, rows));
					const before = editable(loaded.model.blocks);
					for (const [index, name] of NAMES.entries())
						before[name] = index >= first && index <= last ? [name] : [];
					if (rows)
						for (const [index, name] of NAMES.entries())
							before[`${name} b`] =
								index >= first && (index < last || (index === last && !endInline))
									? [`${name} b`]
									: [];
					for (const order of ORDERS) {
						const { blocks } = loaded.model;
						const [held] = blocks as [Table];
						const next: Block[] = rows
							? [
									{
										...held,
										rows: order.map((index) => held.rows[index]!),
										rowProperties: order.map((index) => held.rowProperties![index]!),
									},
									...blocks.slice(1),
								]
							: [...order.map((index) => blocks[index]!), ...blocks.slice(3)];
						if (order === ORDERS[0]) continue;
						const { model, xml } = await saveAndReload(loaded, { ...loaded.model, blocks: next });
						const now = editable(model.blocks);
						expect(now, order.join()).toEqual(before);
						expect(xml.match(/<w:permStart/g)?.length).toBe(xml.match(/<w:permEnd/g)?.length);
					}
				});

	it('leaves the markers of a range away from the moved items as they are', async () => {
		const far =
			paragraph(start + run('Far')) + paragraph(run('Far too')) + end + paragraph(run('Between'));
		const all = sdt(
			undefined,
			NAMES.map((name) => sdt(undefined, paragraph(run(name)), item)).join(''),
			section,
		);
		const loaded = await template(far + all + paragraph(run('After')));
		const { blocks } = loaded.model;
		const next = [0, 1, 2, 4, 3, 5, 6].map((index) => blocks[index]!);
		const { xml } = await saveAndReload(loaded, { ...loaded.model, blocks: next });
		expect(xml.indexOf('Bob')).toBeLessThan(xml.indexOf('Ada'));
		expect(xml.match(/<w:permStart/g)).toHaveLength(1);
		expect(xml).toMatch(/<\/w:p><w:permEnd w:id="4"\/>/);
	});
});

describe('an editable range whose paragraphs are deleted or joined by others', () => {
	const three = (inside: string) =>
		sdt(
			undefined,
			sdt(undefined, paragraph(run('I1')), item) +
				start +
				sdt(undefined, inside, item) +
				sdt(undefined, paragraph(run('I3')), item),
			section,
		) + paragraph(run('After'));
	const openNames = (blocks: readonly Block[]) =>
		Object.entries(editable(blocks))
			.filter(([, ranges]) => ranges.length)
			.map(([name]) => name);
	const range = { id: '4', group: 'everyone' };

	it('goes with the item that held its end', async () => {
		const loaded = await template(three(paragraph(run('I2') + end)));
		const { blocks } = loaded.model;
		const { model } = await saveAndReload(loaded, {
			...loaded.model,
			blocks: blocks.filter((_, index) => index !== 1),
		});
		expect(openNames(model.blocks)).toEqual([]);
	});

	it.each([
		['start', 0, ['b', 'c']],
		['middle', 1, ['a', 'c']],
		['end', 2, ['a', 'b']],
	])('still covers the rest when the paragraph at its %s is deleted', async (_name, gone, left) => {
		const loaded = await template(
			paragraph(start + run('a')) +
				paragraph(run('b')) +
				paragraph(run('c') + end) +
				paragraph(run('After')) +
				paragraph(run('Last')),
		);
		const { model } = await saveAndReload(loaded, {
			...loaded.model,
			blocks: loaded.model.blocks.filter((_, index) => index !== gone),
		});
		expect(openNames(model.blocks)).toEqual(left);
	});

	it.each([
		['moved', 'After'],
		['new', 'New'],
	])('leaves out a paragraph %s between its last one and its end', async (_name, name) => {
		const loaded = await template(
			start + paragraph(run('a')) + end + paragraph(run('b')) + paragraph(run('After')),
		);
		const [a, b, after] = loaded.model.blocks;
		const extra: Block =
			name === 'New' ? { type: 'paragraph', id: 'new', runs: [{ text: 'New' }] } : after!;
		const { model } = await saveAndReload(loaded, {
			...loaded.model,
			blocks: [a!, extra, b!, ...(name === 'New' ? [after!] : [])],
		});
		expect(openNames(model.blocks)).toEqual(['a']);
	});

	it('gives every range an id of its own that Word can read', async () => {
		const loaded = await template(
			paragraph('<w:permStart w:id="2147483647" w:edGrp="everyone"/>' + run('a')) +
				paragraph(run('b') + '<w:permEnd w:id="2147483647"/>') +
				paragraph(run('c')) +
				paragraph(run('d')),
		);
		const [a, b, c, d] = loaded.model.blocks as Paragraph[];
		// A range added in the same session has the id the split would have taken.
		const added = { ...c!, permissions: [{ ...range, id: '1', from: 0, to: 1 }] };
		const { model, xml } = await saveAndReload(loaded, {
			...loaded.model,
			blocks: [b!, a!, added, d!],
		});
		expect(openNames(model.blocks)).toEqual(['b', 'a', 'c']);
		const ids = [...xml.matchAll(/<w:permStart [^>]*?w:id="(\d+)"/g)].map((match) =>
			Number(match[1]),
		);
		expect(new Set(ids).size).toBe(3);
		expect(Math.max(...ids)).toBeLessThanOrEqual(2147483647);
	});

	it.each([
		['a part of it', { from: 0, to: 1 }, ['a']],
		['a part of it for one person', { group: undefined, user: 'bob', from: 0, to: 1 }, ['a']],
	])('writes %s that took the id of a range between blocks as it is', async (_name, now, left) => {
		const loaded = await template(start + paragraph(run('abc')) + end + paragraph(run('After')));
		const [first, after] = loaded.model.blocks as Paragraph[];
		const { startsOutside: _s, toNext: _n, fromPrevious: _p, ...was } = first!.permissions![0]!;
		const { group, ...rest } = { ...was, ...now };
		const reused = { ...rest, ...(group !== undefined && { group }) };
		const { model, xml } = await saveAndReload(loaded, {
			...loaded.model,
			blocks: [{ ...first!, permissions: [reused] }, after!],
		});
		expect(Object.values(editable(model.blocks)).flat()).toEqual(left);
		expect(xml.match(/<w:permStart /g)).toHaveLength(1);
		expect(xml.includes('w:edGrp')).toBe(group !== undefined);
	});
});
