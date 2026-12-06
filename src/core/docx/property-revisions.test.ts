import { readFile } from 'node:fs/promises';
import { resolve } from 'node:path';
import JSZip from 'jszip';
import { describe, expect, it } from 'vitest';
import { loadDocx } from './index';
import {
	acceptAllRevisions,
	acceptRevision,
	listRevisions,
	rejectAllRevisions,
	rejectRevision,
} from './revision-commands';
import { expectTable } from './test-support/access';
import { indexWordElements, warningsFor } from './parse-warnings';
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

	it('says a table property change resolves with Accept All and Reject All', () => {
		const text = notices('<w:tbl><w:tblGrid><w:tblGridChange w:id="1"/></w:tblGrid></w:tbl>');
		expect(text.some((notice) => notice.startsWith('Tracked table, row and cell property'))).toBe(
			true,
		);
		expect(text.some((notice) => notice.includes('not represented in the document model'))).toBe(
			false,
		);
	});

	it('names tracked cell insertions, deletions and merges as kept but unresolved', () => {
		const text = notices(
			'<w:tbl><w:tr><w:tc><w:tcPr><w:cellIns w:id="1" w:author="A"/></w:tcPr><w:p/></w:tc></w:tr></w:tbl>',
		);
		expect(text).toContain(
			'Tracked cell insertions, deletions and merges are kept as saved and keep their table as authored, but they are not shown or resolved.',
		);
	});
});
