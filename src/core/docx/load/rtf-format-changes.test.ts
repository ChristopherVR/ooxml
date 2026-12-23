import { describe, expect, it } from 'vitest';
import type { Block, Paragraph, Table } from '../model';
import { loadDocx } from '../parse';
import { saveDocx } from '../save';
import { restoreParagraphFormatting } from '../restore-paragraph-format';
import { restoreRunFormatting } from '../restore-run-format';
import { readRtf } from './rtf';
import { loadDocument } from './index';

const encode = (rtf: string) => new TextEncoder().encode(rtf);
const load = async (rtf: string) => (await loadDocument(encode(rtf))).model;
const HEAD = String.raw`{\rtf1\ansi{\*\revtbl{Unknown;}{Ada;}}`;

describe('RTF comment replies', () => {
	const comment = (id: number, body: string, parent = '') =>
		String.raw`{\*\atrfstart ${id}}word{\*\atrfend ${id}}{\*\atnid A}{\*\atnauthor Ada}\chatn {\*\annotation{\*\atnref ${id}}{\*\atndate 1190449866}${parent && String.raw`{\*\atnparent ${parent}}`}\pard\plain ${body}}`;

	it('join the thread of the comment they count back to', async () => {
		const model = await load(
			`${HEAD} ${comment(1, 'First')} ${comment(2, 'Reply', '-1')} ${comment(3, 'Nested', '-1')} ${comment(4, 'Second')} ${comment(5, 'Other', '-1')}\\par}`,
		);
		const comments = model.comments!;
		const named = new Map(comments.map(({ id, text }) => [id, text]));
		expect(comments.map(({ text, parentId }) => [text, parentId && named.get(parentId)])).toEqual([
			['First', undefined],
			['Reply', 'First'],
			['Nested', 'First'],
			['Second', undefined],
			['Other', 'Second'],
		]);
		expect(model.warnings.join('\n')).not.toContain('comment reply');
	});

	it('stand alone, with a notice, when no comment is where they say', async () => {
		const model = await load(`${HEAD} ${comment(1, 'Lost', '-3')}\\par}`);
		expect(model.comments![0]!.parentId).toBeUndefined();
		expect(model.warnings.join('\n')).toContain('comment reply');
	});
});

describe('RTF tracked formatting', () => {
	const RUN = String.raw`${HEAD} a {\b\i\crauth1\crdate1717000906 {\*\oldcprops \b0\crauth1\crdate1717000906 }bold} b\par}`;
	const PARAGRAPH = String.raw`${HEAD}\pard\qc\li720\prauth1\prdate-953780842 {\*\oldpprops \pard\ql\sb120 }text\par\pard plain\par}`;

	it('keeps the formatting text had before', async () => {
		const [paragraph] = (await load(RUN)).blocks as Paragraph[];
		const run = paragraph!.runs.find(({ text }) => text === 'bold')!;
		expect(run).toMatchObject({ bold: true, italic: true });
		expect(run.revision).toMatchObject({ kind: 'formatChange', author: 'Ada' });
		restoreRunFormatting(run);
		// What the old properties do not name was the same.
		expect(run).toMatchObject({ bold: false, italic: true });
		expect(paragraph!.runs.filter((item) => item.revision)).toHaveLength(0);
	});

	it('keeps the formatting a paragraph had before', async () => {
		const [changed, plain] = (await load(PARAGRAPH)).blocks as Paragraph[];
		expect(changed).toMatchObject({ align: 'center', indentLeftTwips: 720 });
		expect(changed!.formatRevision).toMatchObject({ kind: 'paragraphChange', author: 'Ada' });
		expect(plain!.formatRevision).toBeUndefined();
		restoreParagraphFormatting(changed!);
		expect(changed).toMatchObject({ align: 'left', spacingBeforeTwips: 120 });
		expect(changed!.indentLeftTwips).toBeUndefined();
	});

	it('keeps the change of inserted text beside its insertion', async () => {
		const model = await load(
			String.raw`${HEAD}{\revised\revauth1\b\crauth1 {\*\oldcprops \plain }new}\par}`,
		);
		const run = (model.blocks[0] as Paragraph).runs.find(({ text }) => text === 'new')!;
		expect(run.revision?.kind).toBe('insert');
		expect(run.formatRevision?.kind).toBe('formatChange');
	});

	it('leaves a change without its prior properties, and a pasted fragment, as they look', async () => {
		const model = await load(String.raw`${HEAD}{\b\crauth1 bold}\par}`);
		expect(JSON.stringify(model.blocks)).not.toContain('formatChange');
		const { model: pasted } = await readRtf(encode(PARAGRAPH), undefined, true);
		expect(JSON.stringify(pasted.blocks)).not.toContain('paragraphChange');
	});
});

describe('RTF bookmarks outside the main text', () => {
	const names = (blocks: readonly Block[] | undefined) =>
		(blocks ?? []).flatMap((block) =>
			block.type === 'paragraph'
				? (block.bookmarkAnchors?.anchors ?? []).map(
						({ name, edge, offset }) => `${edge} ${name} ${offset}`,
					)
				: [],
		);

	it('are kept in headers, footers and notes', async () => {
		const model = await load(
			String.raw`{\rtf1\ansi{\header One {\*\bkmkstart Head}two{\*\bkmkend Head}\par}{\footer {\*\bkmkstart Foot}x\par y{\*\bkmkend Foot}\par}
Body{\footnote\pard\plain\chftn  see {\*\bkmkstart Note}here{\*\bkmkend Note}}\par}`,
		);
		const [section] = model.sections!;
		expect(names(section!.headers?.default?.blocks)).toEqual(['start Head 4', 'end Head 7']);
		expect(names(section!.footers?.default?.blocks)).toEqual(['start Foot 0', 'end Foot 1']);
		// The number of the note is one position.
		expect(names(model.footnotes?.[0]?.blocks)).toEqual(['start Note 6', 'end Note 10']);
	});

	it('keep their place in a note that gets its number on import', async () => {
		const model = await load(
			String.raw`{\rtf1\ansi Body{\footnote ab{\*\bkmkstart Note}c{\*\bkmkend Note}}\par}`,
		);
		expect(names(model.footnotes?.[0]?.blocks)).toEqual(['start Note 3', 'end Note 4']);
	});

	it('do not repeat a name of the main text', async () => {
		const model = await load(
			String.raw`{\rtf1\ansi {\*\bkmkstart Same}a{\*\bkmkend Same}{\footnote {\*\bkmkstart same}b{\*\bkmkend same}}\par}`,
		);
		expect((model.blocks[0] as Paragraph).bookmarks).toEqual(['Same']);
		expect(names(model.footnotes?.[0]?.blocks)).toEqual([]);
	});
});

describe('RTF table margins and rows that start elsewhere', () => {
	it('reads the margins of the table, of a row that differs and of a cell', async () => {
		const [table] = (
			await load(
				String.raw`{\rtf1\ansi\trowd\trgaph108\trpaddt20\trpaddft3\trpaddl150\trpaddfl0\cellx2000\clpadt300\clpadft3\cellx4000\intbl A\cell B\cell\row
\trowd\trgaph50\cellx2000\cellx4000\intbl C\cell D\cell\row\pard End\par}`,
			)
		).blocks as Table[];
		expect(table!.cellMargins).toEqual({ top: 20, left: 108, right: 108 });
		// Word reads and writes \clpadt as the left margin.
		expect(table!.rows[0]!.map((cell) => cell.margins)).toEqual([undefined, { left: 300 }]);
		expect(table!.rows[1]!.map((cell) => cell.margins)).toEqual([
			{ left: 50, right: 50 },
			{ left: 50, right: 50 },
		]);
	});

	it('puts rows of different starts and cells on one grid, also after a save', async () => {
		const model = await load(
			String.raw`{\rtf1\ansi\trowd\trleft200\cellx1200\cellx3200\intbl A\cell B\cell\row
\trowd\trleft700\cellx3200\intbl C\cell\row\trowd\trleft200\cellx1200\intbl D\cell\row\pard End\par}`,
		);
		const check = (table: Table) => {
			expect(table.indentTwips).toBe(200);
			expect(table.grid).toEqual([500, 500, 2000]);
			expect(table.rows.map((row) => row.map((cell) => cell.gridSpan ?? 1))).toEqual([
				[2, 1],
				[2],
				[2],
			]);
			expect(table.rowProperties?.[1]).toMatchObject({ gridBefore: 1, widthBeforeTwips: 500 });
			expect(table.rowProperties?.[2]).toMatchObject({ gridAfter: 1, widthAfterTwips: 2000 });
		};
		check(model.blocks[0] as Table);
		check((await loadDocx(await saveDocx(model))).model.blocks[0] as Table);
	});

	it('leaves the grid alone when a cell has no usable edge', async () => {
		const [table] = (
			await load(
				String.raw`{\rtf1\ansi\trowd\trleft300\cellx2000\cellx1000\intbl A\cell B\cell\row\pard End\par}`,
			)
		).blocks as Table[];
		expect(table!.indentTwips).toBe(300);
		expect(table!.rows[0]).toHaveLength(2);
		expect(table!.rowProperties?.[0]?.gridBefore).toBeUndefined();
	});
});
