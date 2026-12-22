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
import type { Block, Table } from './model';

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
					if (rows && !endInline) delete before.After;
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
						// The reader does not see an end marker between rows, so the text after the table
						// says nothing there.
						if (rows && !endInline) delete now.After;
						expect(now, order.join()).toEqual(before);
						expect(xml.match(/<w:permStart/g)?.length).toBe(xml.match(/<w:permEnd/g)?.length);
					}
				});

	it('leaves the markers of a range away from the moved items as they are', async () => {
		const far = paragraph(start + run('Far')) + paragraph(run('Far too')) + end;
		const all = sdt(
			undefined,
			NAMES.map((name) => sdt(undefined, paragraph(run(name)), item)).join(''),
			section,
		);
		const loaded = await template(far + all + paragraph(run('After')));
		const { blocks } = loaded.model;
		const next = [0, 1, 3, 2, 4, 5].map((index) => blocks[index]!);
		const { xml } = await saveAndReload(loaded, { ...loaded.model, blocks: next });
		expect(xml.indexOf('Bob')).toBeLessThan(xml.indexOf('Ada'));
		expect(xml.match(/<w:permStart/g)).toHaveLength(1);
		expect(xml).toMatch(/<\/w:p><w:permEnd w:id="4"\/>/);
	});
});
