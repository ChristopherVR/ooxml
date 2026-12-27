import { readFile } from 'node:fs/promises';
import { resolve } from 'node:path';
import JSZip from 'jszip';
import { describe, expect, it } from 'vitest';
import { loadDocx } from './index';
import type { Table } from './model';
import { resolveTablePropertyRevisions } from './property-revisions';
import {
	acceptAllRevisions,
	acceptRevision,
	listRevisions,
	rejectAllRevisions,
	rejectRevision,
} from './revision-commands';
import { expectTable } from './test-support/access';
import { indexWordElements, warningsFor } from './parse-warnings';
import { twips } from './units';
import { parseXml, WORD_NS } from './xml';

// Saved by Word 16 with Track Changes on (`__fixtures__/property-revisions/generate.ps1`), with
// Word's own Reject All of each.
const FIXTURES = resolve(__dirname, '__fixtures__/property-revisions');
const fixture = async (name: string) =>
	new Uint8Array(await readFile(resolve(FIXTURES, `${name}.docx`)));

async function documentXml(bytes: Uint8Array | ArrayBuffer): Promise<string> {
	return (await JSZip.loadAsync(bytes)).file('word/document.xml')!.async('string');
}

/** The property elements of the body: tables' and sections', without session ids. */
function properties(xml: string): string[] {
	const body = xml
		.slice(xml.indexOf('<w:body>'))
		// A change element nests the properties it records; take it out before matching.
		.replace(/<w:(\w+)Change\b[\s\S]*?<\/w:\1Change>/g, '<!--change-->');
	return [
		...body.matchAll(
			/<w:(tblPr|tblGrid|trPr|tblPrEx|tcPr|sectPr)\b[^>]*?(?:\/>|>[\s\S]*?<\/w:\1>)/g,
		),
	].map(([element]) =>
		element
			.replace(/ w:rsid\w*="[^"]*"/g, '')
			.replace(/ (w:date|w16du:dateUtc)="[^"]*"/g, '')
			// Word drops property elements that only state a default when it resolves a change.
			.replace(/<w:tblPrEx\/>|<w:trPr\/>/g, ''),
	);
}

describe('table and section property revisions', () => {
	for (const name of ['table-style', 'cell-shading', 'row-height', 'section-margins'])
		describe(name, () => {
			it("lists the change once, as Word's Revisions collection does", async () => {
				const { model } = await loadDocx(await fixture(name));
				const entries = listRevisions(model);
				expect(entries).toHaveLength(1);
				expect(entries[0]!.kind).toBe(name.startsWith('section') ? 'sectionChange' : 'tableChange');
				expect(entries[0]!.author).toBe('Test User');
			});

			it('accepting keeps the properties and drops every change element', async () => {
				const loaded = await loadDocx(await fixture(name));
				const accepted = acceptAllRevisions(loaded.model);
				expect(listRevisions(accepted)).toEqual([]);
				const xml = await documentXml(await loaded.save(accepted));
				expect(xml).not.toMatch(/PrChange|PrExChange|tblGridChange/);
				const word = await documentXml(await fixture(`${name}-accepted`));
				expect(properties(xml)).toEqual(properties(word));
				expect(listRevisions((await loadDocx(await loaded.save(accepted))).model)).toEqual([]);
			});

			it("rejecting restores the snapshot as Word's Reject All does", async () => {
				const loaded = await loadDocx(await fixture(name));
				const rejected = rejectAllRevisions(loaded.model);
				const xml = await documentXml(await loaded.save(rejected));
				const word = await documentXml(await fixture(`${name}-rejected`));
				expect(properties(xml)).toEqual(properties(word));
				const reopened = await loadDocx(await loaded.save(rejected));
				expect(listRevisions(reopened.model)).toEqual([]);
			});
		});

	it('resolves a table entry by its id and keeps the others', async () => {
		const loaded = await loadDocx(await fixture('cell-shading'));
		const [entry] = listRevisions(loaded.model);
		const table = expectTable(loaded.model.blocks[0]);
		expect(table.rows[0]![0]!.shadingFill).toBe('#FFFF00');
		const rejected = expectTable(rejectRevision(loaded.model, entry!.id).blocks[0]);
		expect(rejected.rows[0]![0]!.shadingFill).toBeUndefined();
		expect(rejected.rows[0]![0]!.formatRevision).toBeUndefined();
		expect(rejected.formatRevision).toBeUndefined();
		expect(rejected.gridRevision).toBeUndefined();
		const accepted = expectTable(acceptRevision(loaded.model, entry!.id).blocks[0]);
		expect(accepted.rows[0]![0]!.shadingFill).toBe('#FFFF00');
	});

	it('puts the columns back in a table none of whose rows fills the grid', () => {
		const cell = (id: string) => ({ paragraphs: [{ type: 'paragraph' as const, id, runs: [] }] });
		const table: Table = {
			type: 'table',
			id: 't',
			grid: [3000, 1000, 2000].map(twips),
			gridRevision: {
				kind: 'tableChange',
				id: 'g',
				author: 'A',
				previousProperties: { grid: [2000, 2000, 2000] },
			},
			rows: [
				[cell('a'), cell('b')],
				[cell('c'), cell('d')],
			],
			rowProperties: [{ gridAfter: 1 }, { gridBefore: 1 }],
		};
		resolveTablePropertyRevisions(table, 'reject');
		expect(table.grid).toEqual([2000, 2000, 2000]);
	});

	it('filters Accept All by formatting and by reviewer', async () => {
		const { model } = await loadDocx(await fixture('section-margins'));
		expect(listRevisions(acceptAllRevisions(model, { formatting: false }))).toHaveLength(1);
		expect(listRevisions(acceptAllRevisions(model, { authors: ['Someone'] }))).toHaveLength(1);
		expect(listRevisions(acceptAllRevisions(model, { formatting: true }))).toEqual([]);
		const section = rejectAllRevisions(model, { authors: ['Test User'] }).sections![0]!;
		expect(section.marginTopTwips).toBe(1440);
		expect(section.verticalAlign).toBeUndefined();
		expect(section.columns.count).toBe(2);
	});
});

describe('load notices for tracked table changes', () => {
	const notices = (body: string) =>
		warningsFor(
			indexWordElements(
				parseXml(`<w:document xmlns:w="${WORD_NS}"><w:body>${body}</w:body></w:document>`),
			),
		);

	it('gives no notice for table property changes or cell marks, which are shown and resolved', () => {
		const text = notices(
			'<w:tbl><w:tblGrid><w:tblGridChange w:id="1"/></w:tblGrid><w:tr><w:tc><w:tcPr><w:cellIns w:id="2" w:author="A"/></w:tcPr><w:p/></w:tc></w:tr></w:tbl>',
		);
		expect(text.filter((notice) => /table|cell/i.test(notice))).toEqual([]);
	});
});
