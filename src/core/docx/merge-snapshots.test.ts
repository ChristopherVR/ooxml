import JSZip from 'jszip';
import { describe, expect, it } from 'vitest';
import { mergeDocxSnapshots } from './merge-snapshots';
import { loadDocx } from './parse';
import { saveDocx } from './save';
import { createDocument } from './model';
import { NS } from '../xml/namespaces';
import type { SnapshotMergeResult } from '../opc/merge-snapshots';

const paragraph = (text: string, id = 'A', properties = '') =>
	`<w:p w14:paraId="${id}"><w:r>${properties}<w:t>${text}</w:t></w:r></w:p>`;
const contentType =
	'application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml';
async function docx(body: string, extra: Record<string, string | Uint8Array> = {}) {
	const zip = new JSZip();
	zip.file(
		'[Content_Types].xml',
		`<Types xmlns="${NS.contentTypes}"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Default Extension="bin" ContentType="application/octet-stream"/><Override PartName="/word/document.xml" ContentType="${contentType}"/></Types>`,
	);
	zip.file(
		'_rels/.rels',
		`<Relationships xmlns="${NS.rels}"><Relationship Id="rId1" Type="${NS.r}/officeDocument" Target="word/document.xml"/></Relationships>`,
	);
	zip.file(
		'word/document.xml',
		`<w:document xmlns:w="${NS.w}" xmlns:w14="http://schemas.microsoft.com/office/word/2010/wordml" xmlns:r="${NS.r}"><w:body>${body}<w:sectPr/></w:body></w:document>`,
	);
	for (const [name, bytes] of Object.entries(extra)) zip.file(name, bytes);
	return zip.generateAsync({ type: 'uint8array' });
}
async function mergedZip(result: SnapshotMergeResult) {
	expect(result.status, result.status === 'unresolved' ? result.issues.join('\n') : '').toBe(
		'merged',
	);
	if (result.status !== 'merged') throw new Error('Expected merged DOCX');
	return JSZip.loadAsync(result.bytes);
}
async function mergedXml(base: Uint8Array, local: Uint8Array, remote: Uint8Array) {
	return (await mergedZip(await mergeDocxSnapshots(base, local, remote)))
		.file('word/document.xml')!
		.async('string');
}

describe('mergeDocxSnapshots', () => {
	it('retains concurrent same-position insertions in a deterministic order', async () => {
		const base = await docx(paragraph('Hello'));
		const local = await docx(paragraph('A Hello'));
		const remote = await docx(paragraph('B Hello'));
		expect(await mergedXml(base, local, remote)).toContain('A B Hello');
		expect(await mergedXml(base, remote, local)).toContain('A B Hello');
	});

	it('asks which of two new versions of one paragraph to keep', async () => {
		const base = await docx(paragraph('Remote note: Shared Word document. Local note'));
		const local = await docx(paragraph('Local version retained.'));
		const remote = await docx(paragraph('Remote version retained.'));
		expect((await mergeDocxSnapshots(base, local, remote)).status).toBe('unresolved');
		expect((await mergeDocxSnapshots(base, remote, local)).status).toBe('unresolved');
	});

	it('combines non-overlapping edits to one text run and produces a loadable document', async () => {
		const base = await docx(paragraph('Hello world'));
		const result = await mergeDocxSnapshots(
			base,
			await docx(paragraph('Dear Hello world')),
			await docx(paragraph('Hello world!')),
		);
		const zip = await mergedZip(result);
		expect(await zip.file('word/document.xml')!.async('string')).toContain('Dear Hello world!');
		if (result.status === 'merged') {
			const loaded = await loadDocx(result.bytes);
			expect(loaded.model.blocks.length).toBeGreaterThan(0);
		}
	});

	it('combines edits to different identified paragraphs without changing their order', async () => {
		const base = await docx(paragraph('Alpha') + paragraph('Beta', 'B'));
		const xml = await mergedXml(
			base,
			await docx(paragraph('Alpha local') + paragraph('Beta', 'B')),
			await docx(paragraph('Alpha') + paragraph('Beta remote', 'B')),
		);
		expect(xml).toContain('Alpha local');
		expect(xml).toContain('Beta remote');
		expect(xml.indexOf('Alpha local')).toBeLessThan(xml.indexOf('Beta remote'));
	});

	it('combines aligned paragraphs without IDs while refusing a concurrent reorder', async () => {
		const p = (text: string) => paragraph(text).replace(' w14:paraId="A"', '');
		const base = await docx(p('Alpha') + p('Beta'));
		const local = await docx(p('Alpha local') + p('Beta'));
		const remote = await docx(p('Alpha') + p('Beta remote'));
		expect(await mergedXml(base, local, remote)).toContain('Beta remote');
		const reordered = await mergeDocxSnapshots(base, await docx(p('Beta') + p('Alpha')), remote);
		expect(reordered.status).toBe('unresolved');
	});

	it('combines a branch that edits, adds and removes paragraphs without IDs with another', async () => {
		const p = (text: string) => paragraph(text).replace(' w14:paraId="A"', '');
		const base = await docx(['One', 'Two', 'Three', 'Four'].map(p).join(''));
		const local = await docx(['One local', 'Two', 'Added', 'Four'].map(p).join(''));
		const remote = await docx(['One', 'Two', 'Three', 'Four remote', 'End'].map(p).join(''));
		const texts = (xml: string) => [...xml.matchAll(/<w:t>([^<]*)/gu)].map(([, text]) => text);
		const expected = ['One local', 'Two', 'Added', 'Four remote', 'End'];
		expect(texts(await mergedXml(base, local, remote))).toEqual(expected);
		expect(texts(await mergedXml(base, remote, local))).toEqual(expected);
		const clash = await docx(['One', 'Two', 'Three remote', 'Four', 'End'].map(p).join(''));
		const removed = await docx(['One local', 'Two', 'Four'].map(p).join(''));
		expect((await mergeDocxSnapshots(base, removed, clash)).status).toBe('unresolved');
	});

	it('keeps independent run formatting and text edits on the same run', async () => {
		const base = await docx(paragraph('Heading', 'A', '<w:rPr><w:b w:val="0"/></w:rPr>'));
		const xml = await mergedXml(
			base,
			await docx(paragraph('Heading', 'A', '<w:rPr><w:b w:val="1"/></w:rPr>')),
			await docx(paragraph('New Heading', 'A', '<w:rPr><w:b w:val="0"/></w:rPr>')),
		);
		expect(xml).toContain('w:val="1"');
		expect(xml).toContain('New Heading');
	});

	it('preserves independent opaque parts and one-sided structural additions', async () => {
		const media = new Uint8Array([1, 2, 3, 255]);
		const base = await docx(paragraph('Base'), { 'word/media/opaque.bin': new Uint8Array([0]) });
		const result = await mergeDocxSnapshots(
			base,
			await docx(paragraph('Base') + paragraph('Added', 'B'), { 'word/media/opaque.bin': media }),
			await docx(paragraph('Base remote'), { 'word/media/opaque.bin': new Uint8Array([0]) }),
		);
		const zip = await mergedZip(result);
		expect(await zip.file('word/media/opaque.bin')!.async('uint8array')).toEqual(media);
		const xml = await zip.file('word/document.xml')!.async('string');
		expect(xml).toContain('Added');
		expect(xml).toContain('Base remote');
	});

	it('gives tracked changes and ranges with one id their own, and asks about names', async () => {
		const p = (id: string, text: string, before = '') =>
			paragraph(text, id).replace('<w:r>', `${before}<w:r>`);
		const range = (id: number, name: string, kind = 'bookmark') =>
			`<w:${kind}Start w:id="${id}" w:name="${name}"/><w:${kind}End w:id="${id}"/>`;
		const change = (id: number) =>
			`<w:ins w:id="${id}" w:author="A"><w:r><w:t>new</w:t></w:r></w:ins>`;
		const base = await docx(p('A', 'One') + p('B', 'Two'));
		const merge = async (local: string, remote: string) =>
			mergeDocxSnapshots(
				base,
				await docx(p('A', 'One', local) + p('B', 'Two')),
				await docx(p('A', 'One') + p('B', 'Two', remote)),
			);
		const ids = async (result: SnapshotMergeResult) =>
			[
				...(await (await mergedZip(result)).file('word/document.xml')!.async('string')).matchAll(
					/<w:(\w+)[^>]* w:id="(\d+)"/gu,
				),
			].map(([, name, id]) => `${name} ${id}`);
		expect(await ids(await merge(change(1), change(1)))).toEqual(['ins 1', 'ins 0']);
		expect(await ids(await merge(range(1, 'x'), range(1, 'y')))).toEqual([
			'bookmarkStart 1',
			'bookmarkEnd 1',
			'bookmarkStart 0',
			'bookmarkEnd 0',
		]);
		expect(await ids(await merge(range(1, '_GoBack'), range(1, '_GoBack')))).toEqual([
			'bookmarkStart 1',
			'bookmarkEnd 1',
		]);
		expect((await merge(range(1, 'x'), range(2, 'X'))).status).toBe('unresolved');
		const comment = '<w:commentRangeStart w:id="1"/><w:commentRangeEnd w:id="1"/>';
		expect((await merge(comment, comment)).status).toBe('unresolved');
	});

	it.each([
		['with', true],
		['without', false],
	])('combines larger text everywhere with an added paragraph, %s IDs', async (_what, ids) => {
		const body = (items: readonly (readonly [string, string])[], properties = '') =>
			docx(
				items
					.map(([id, text]) => paragraph(text, id, properties))
					.map((p) => (ids ? p : p.replace(/ w14:paraId="\w+"/u, '')))
					.join(''),
			);
		const three = [
			['1', 'One'],
			['2', 'Two'],
			['3', 'Three'],
		] as const;
		const xml = await mergedXml(
			await body(three),
			await body(three, '<w:rPr><w:sz w:val="40"/></w:rPr>'),
			await body([three[0], ['4', 'Added'], three[1], three[2]]),
		);
		expect([...xml.matchAll(/<w:t>([^<]*)/gu)].map(([, text]) => text)).toEqual([
			'One',
			'Added',
			'Two',
			'Three',
		]);
		expect(xml.match(/<w:sz /gu)).toHaveLength(3);
	});

	it('asks when one rewrites paragraphs without IDs and the other formats one of them', async () => {
		const p = (text: string, properties = '') =>
			paragraph(text, 'A', properties).replace(' w14:paraId="A"', '');
		const result = await mergeDocxSnapshots(
			await docx(p('A') + p('B') + p('C')),
			await docx(p('B2') + p('N') + p('C')),
			await docx(p('A') + p('B', '<w:rPr><w:b/></w:rPr>') + p('C')),
		);
		expect(result.status).toBe('unresolved');
	});

	it('asks when both moved an identified paragraph into different cells', async () => {
		const cell = (...texts: string[]) => `<w:tc>${texts.join('')}</w:tc>`;
		const body = (first: string, one: string, two: string) =>
			docx(
				`${first}<w:tbl><w:tr>${cell(paragraph('One', '1'), one)}${cell(paragraph('Two', '2'), two)}</w:tr></w:tbl>${paragraph('End', '3')}`,
			);
		const moved = paragraph('Moved', '4');
		const result = await mergeDocxSnapshots(
			await body(moved, '', ''),
			await body('', moved, ''),
			await body('', '', moved),
		);
		expect(result.status).toBe('unresolved');
	});

	it('asks when both moved a paragraph and one of them also edited it', async () => {
		const cell = (text: string) =>
			`<w:tc>${text ? `<w:p><w:r><w:t>${text}</w:t></w:r></w:p>` : '<w:p/>'}</w:tc>`;
		const body = (above: string, one: string, two: string) =>
			docx(`${above}<w:tbl><w:tr>${cell(one)}${cell(two)}</w:tr></w:tbl><w:p/>`);
		const moved = '<w:p><w:r><w:t>move me now</w:t></w:r></w:p>';
		const versions = [await body(moved, '', ''), await body('', '', 'move me right now')] as const;
		const base = await body('', 'move me now', '');
		for (const [local, remote] of [versions, [...versions].reverse() as [Uint8Array, Uint8Array]]) {
			expect((await mergeDocxSnapshots(base, local, remote)).status).toBe('unresolved');
		}
	});

	it('asks when both changed one number that is split over runs', async () => {
		const body = (...runs: string[]) =>
			docx(
				`<w:p w14:paraId="A">${runs.map((text) => `<w:r><w:t>${text}</w:t></w:r>`).join('')}</w:p>`,
			);
		const result = await mergeDocxSnapshots(
			await body('Total 1', '50'),
			await body('Total 2', '50'),
			await body('Total 1', '25'),
		);
		expect(result.status).toBe('unresolved');
	});

	it('retains unknown XML extensions inside a paragraph being merged', async () => {
		const decorate = (text: string) =>
			paragraph(text).replace(
				'</w:p>',
				'<custom:payload xmlns:custom="urn:merge-test" value="opaque"><custom:data>untouched</custom:data></custom:payload></w:p>',
			);
		const xml = await mergedXml(
			await docx(decorate('Hello')),
			await docx(decorate('Dear Hello')),
			await docx(decorate('Hello!')),
		);
		expect(xml).toContain('Dear Hello!');
		expect(xml).toContain('value="opaque"');
		expect(xml).toContain('untouched');
	});

	it('does not merge overlapping text replacements or deletion versus editing', async () => {
		const base = await docx(paragraph('Original'));
		expect(
			(
				await mergeDocxSnapshots(
					base,
					await docx(paragraph('Local')),
					await docx(paragraph('Remote')),
				)
			).status,
		).toBe('unresolved');
		expect(
			(await mergeDocxSnapshots(base, await docx(''), await docx(paragraph('Remote')))).status,
		).toBe('unresolved');
	});

	it('does not invent run alignment or silently lose concurrent opaque edits', async () => {
		const base = await docx(paragraph('Original'), {
			'word/media/opaque.bin': new Uint8Array([0]),
		});
		const local = await docx(
			'<w:p w14:paraId="A"><w:r><w:t>Ori</w:t></w:r><w:r><w:t>ginal</w:t></w:r></w:p>',
			{ 'word/media/opaque.bin': new Uint8Array([0]) },
		);
		expect(
			(
				await mergeDocxSnapshots(
					base,
					local,
					await docx(paragraph('Original remote'), {
						'word/media/opaque.bin': new Uint8Array([0]),
					}),
				)
			).status,
		).toBe('unresolved');
		expect(
			(
				await mergeDocxSnapshots(
					base,
					await docx(paragraph('Original'), { 'word/media/opaque.bin': new Uint8Array([1]) }),
					await docx(paragraph('Original'), { 'word/media/opaque.bin': new Uint8Array([2]) }),
				)
			).status,
		).toBe('unresolved');
	});

	it('refuses collisions between independently added paragraph identities', async () => {
		const base = await docx(paragraph('Base'));
		expect(
			(
				await mergeDocxSnapshots(
					base,
					await docx(paragraph('Base') + paragraph('Local new', 'B')),
					await docx(paragraph('Base') + paragraph('Remote new', 'B')),
				)
			).status,
		).toBe('unresolved');
	});

	it('merges actual DOCX-writer output with different last-modified metadata', async () => {
		const model = createDocument();
		model.blocks = [{ type: 'paragraph', id: 'p1', runs: [{ text: 'Hello world' }] }];
		model.properties = { title: 'Merge fixture', lastModifiedBy: 'Base author' };
		const base = await saveDocx(model);
		const edit = async (text: string, author: string, at: string) => {
			const loaded = await loadDocx(base);
			const first = loaded.model.blocks[0];
			if (first?.type !== 'paragraph' || !first.runs[0])
				throw new Error('Missing fixture paragraph');
			first.runs[0].text = text;
			return loaded.save(loaded.model, undefined, { modified: { author, at: new Date(at) } });
		};
		const result = await mergeDocxSnapshots(
			base,
			await edit('Dear Hello world', 'Local author', '2026-11-04T00:00:00Z'),
			await edit('Hello world!', 'Remote author', '2026-11-04T00:01:00Z'),
		);
		const zip = await mergedZip(result);
		expect(await zip.file('word/document.xml')!.async('string')).toContain('Dear Hello world!');
		if (result.status === 'merged') {
			const loaded = await loadDocx(result.bytes);
			const first = loaded.model.blocks[0];
			expect(first?.type === 'paragraph' && first.runs.map((run) => run.text).join('')).toBe(
				'Dear Hello world!',
			);
		}
	});

	it('does not leave duplicate separator notes when both versions add the first footnote', async () => {
		const base = await docx(paragraph('Alpha', '1') + paragraph('Beta', '2'));
		const withFirstFootnote = (
			bodyXml: string,
			sepParaId: string,
			contParaId: string,
			noteParaId: string,
			noteText: string,
		) =>
			docx(bodyXml, {
				'word/footnotes.xml':
					`<?xml version="1.0" encoding="UTF-8" standalone="yes"?>` +
					`<w:footnotes xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:w14="http://schemas.microsoft.com/office/word/2010/wordml">` +
					`<w:footnote w:type="separator" w:id="-1"><w:p w14:paraId="${sepParaId}"><w:r><w:separator/></w:r></w:p></w:footnote>` +
					`<w:footnote w:type="continuationSeparator" w:id="0"><w:p w14:paraId="${contParaId}"><w:r><w:continuationSeparator/></w:r></w:p></w:footnote>` +
					`<w:footnote w:id="1"><w:p w14:paraId="${noteParaId}"><w:r><w:t>${noteText}</w:t></w:r></w:p></w:footnote>` +
					`</w:footnotes>`,
				'word/_rels/document.xml.rels':
					`<?xml version="1.0" encoding="UTF-8" standalone="yes"?>` +
					`<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">` +
					`<Relationship Id="rIdFn" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/footnotes" Target="footnotes.xml"/>` +
					`</Relationships>`,
			});
		const local = await withFirstFootnote(
			'<w:p w14:paraId="1"><w:r><w:t>Alpha</w:t></w:r><w:r><w:footnoteReference w:id="1"/></w:r></w:p>' +
				paragraph('Beta', '2'),
			'AAAA0001',
			'AAAA0002',
			'AAAA0003',
			'Local note',
		);
		const remote = await withFirstFootnote(
			paragraph('Alpha', '1') +
				'<w:p w14:paraId="2"><w:r><w:t>Beta</w:t></w:r><w:r><w:footnoteReference w:id="1"/></w:r></w:p>',
			'BBBB0001',
			'BBBB0002',
			'BBBB0003',
			'Remote note',
		);
		const result = await mergeDocxSnapshots(base, local, remote);
		const zip = await mergedZip(result);
		const footnotesXml = await zip.file('word/footnotes.xml')!.async('string');
		expect(footnotesXml.match(/w:type="separator"/gu)).toHaveLength(1);
		expect(footnotesXml.match(/w:type="continuationSeparator"/gu)).toHaveLength(1);
		expect(footnotesXml).toContain('Local note');
		expect(footnotesXml).toContain('Remote note');
	});
});
