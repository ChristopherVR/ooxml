import JSZip from 'jszip';
import { expect, it } from 'vitest';
import type { DocumentModel } from '../model';
import { loadDocx } from '../parse';
import { acceptAllRevisions, rejectAllRevisions } from '../revision-commands';
import { COMPARE_OPTIONS, docx, p, texts } from '../test-support/compare-docs';
import { compareDocuments } from './compare';

const W = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
const R = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
const P = 'http://schemas.openxmlformats.org/package/2006/relationships';
type Kind = 'footnote' | 'endnote';
type Sample = readonly [Kind, number, string, string?, string?];

const fixture = (...samples: Sample[]) => fixtureWithLayout('body', ...samples);

async function fixtureWithLayout(layout: 'body' | 'table', ...samples: Sample[]) {
	const paragraphs = samples.map(
		([kind, id, , anchor, after]) =>
			'<w:p><w:r><w:t>' +
			(anchor ?? (kind === 'footnote' ? 'Reference one' : 'Reference two')) +
			'</w:t></w:r><w:r><w:' +
			kind +
			'Reference w:id="' +
			id +
			'"/></w:r>' +
			(after ? '<w:r><w:t xml:space="preserve">' + after + '</w:t></w:r>' : '') +
			'</w:p>',
	);
	const body =
		layout === 'table'
			? '<w:tbl><w:tblPr/><w:tblGrid><w:gridCol w:w="2000"/><w:gridCol w:w="2000"/></w:tblGrid>' +
				paragraphs
					.map(
						(paragraph, index) =>
							'<w:tr><w:tc>' +
							paragraph +
							'</w:tc><w:tc><w:p><w:r><w:t>Stable companion ' +
							index +
							'</w:t></w:r></w:p></w:tc></w:tr>',
					)
					.join('') +
				'</w:tbl><w:p/>'
			: paragraphs.join('');
	const zip = await JSZip.loadAsync(
		await docx(body || '<w:p><w:r><w:t>Reference one</w:t></w:r></w:p>'),
	);
	const rels: string[] = [];
	for (const kind of ['footnote', 'endnote'] as const) {
		const notes = samples.filter(([type]) => type === kind);
		if (!notes.length) continue;
		const part = kind + 's';
		const blocks = notes
			.map(
				([, id, content]) =>
					'<w:' +
					kind +
					' w:id="' +
					id +
					'"><w:p><w:r><w:' +
					kind +
					'Ref/></w:r><w:r><w:t>' +
					content +
					'</w:t></w:r></w:p></w:' +
					kind +
					'>',
			)
			.join('');
		zip.file(
			'word/' + part + '.xml',
			'<w:' + part + ' xmlns:w="' + W + '">' + blocks + '</w:' + part + '>',
		);
		rels.push(
			'<Relationship Id="' + part + '" Type="' + R + '/' + part + '" Target="' + part + '.xml"/>',
		);
	}
	if (rels.length)
		zip.file(
			'word/_rels/document.xml.rels',
			'<Relationships xmlns="' + P + '">' + rels.join('') + '</Relationships>',
		);
	return zip.generateAsync({ type: 'uint8array' });
}

function visibleNotes(model: DocumentModel): string[] {
	return model.blocks
		.flatMap((block) =>
			block.type === 'paragraph'
				? [block]
				: block.rows.flatMap((row) => row.flatMap((cell) => cell.paragraphs)),
		)
		.flatMap((paragraph) =>
			paragraph.runs.flatMap((run) => {
				const ref = run.noteReference;
				if (!ref) return [];
				const notes = ref.kind === 'footnote' ? model.footnotes : model.endnotes;
				return texts(notes?.find((note) => note.id === ref.id)?.blocks ?? []);
			}),
		);
}

it('pairs footnote and endnote references despite different package ids', async () => {
	const original = await fixture(['footnote', 3, 'Old citation'], ['endnote', 4, 'Old appendix']);
	const revised = await fixture(['footnote', 8, 'New citation'], ['endnote', 9, 'New appendix']);
	const result = await compareDocuments(original, revised, COMPARE_OPTIONS);
	expect(result.notCompared).not.toContain('notes');
	const zip = await JSZip.loadAsync(result.bytes);
	expect(await zip.file('word/document.xml')!.async('string')).not.toMatch(/<w:(ins|del) /);
	for (const path of ['footnotes', 'endnotes']) {
		const xml = await zip.file('word/' + path + '.xml')!.async('string');
		expect(xml).toContain('<w:delText>Old</w:delText>');
		expect(xml).toContain('<w:t>New</w:t>');
	}
	for (const [resolve, expected] of [
		[acceptAllRevisions, 'New'],
		[rejectAllRevisions, 'Old'],
	] as const) {
		const loaded = await loadDocx(result.bytes);
		const reloaded = await loadDocx(await loaded.save(resolve(loaded.model)));
		expect(visibleNotes(reloaded.model)).toEqual([expected + ' citation', expected + ' appendix']);
	}
});

it('carries a deleted note under a deleted reference and restores it on rejection', async () => {
	const original = await fixture(['footnote', 1, 'Old citation']);
	const revised = await fixture();
	const result = await compareDocuments(original, revised, COMPARE_OPTIONS);
	expect(result.notCompared).not.toContain('notes');
	const zip = await JSZip.loadAsync(result.bytes);
	expect(await zip.file('word/document.xml')!.async('string')).toMatch(
		/<w:del [^>]+><w:r><w:footnoteReference/,
	);
	expect(await zip.file('word/footnotes.xml')!.async('string')).toContain(
		'<w:delText>Old citation</w:delText>',
	);
	for (const [resolve, expected] of [
		[acceptAllRevisions, []],
		[rejectAllRevisions, ['Old citation']],
	] as const) {
		const loaded = await loadDocx(result.bytes);
		const reloaded = await loadDocx(await loaded.save(resolve(loaded.model)));
		expect(visibleNotes(reloaded.model)).toEqual(expected);
	}
});

it('does not match unrelated references that reuse a package-local note id', async () => {
	const original = await fixture(['footnote', 1, 'Removed note', 'Old reference']);
	const revised = await fixture(['footnote', 1, 'Inserted note', 'Another reference']);
	const result = await compareDocuments(original, revised, COMPARE_OPTIONS);
	const zip = await JSZip.loadAsync(result.bytes);
	const xml = await zip.file('word/document.xml')!.async('string');
	expect(xml).toMatch(/<w:del [^>]+>[\s\S]*?<w:footnoteReference w:id="2"/);
	expect(xml).toMatch(/<w:ins [^>]+>[\s\S]*?<w:footnoteReference w:id="1"/);
	for (const [resolve, expected] of [
		[acceptAllRevisions, 'Inserted note'],
		[rejectAllRevisions, 'Removed note'],
	] as const) {
		const loaded = await loadDocx(result.bytes);
		const reloaded = await loadDocx(await loaded.save(resolve(loaded.model)));
		expect(visibleNotes(reloaded.model)).toEqual([expected]);
	}
});

it.each([
	['before', 'body'],
	['after', 'body'],
	['before', 'table'],
	['after', 'table'],
] as const)(
	'keeps note references while nearby text changes %s them in a %s',
	async (side, layout) => {
		const original = await fixtureWithLayout(
			layout,
			['footnote', 3, 'Old citation', 'The research report', ' lists safety findings.'],
			['endnote', 4, 'Old appendix', 'The control group', ' has early results.'],
		);
		const revised = await fixtureWithLayout(
			layout,
			[
				'footnote',
				9,
				'New citation',
				side === 'before' ? 'Revised research report' : 'The research report',
				side === 'after' ? ' is ready.' : ' lists safety findings.',
			],
			[
				'endnote',
				8,
				'New appendix',
				side === 'before' ? 'One specific control group' : 'The control group',
				side === 'after' ? ' needs another sample.' : ' has early results.',
			],
		);
		const result = await compareDocuments(original, revised, COMPARE_OPTIONS);
		expect(result.notCompared).not.toContain('notes');
		const zip = await JSZip.loadAsync(result.bytes);
		const body = await zip.file('word/document.xml')!.async('string');
		expect(body.match(/<w:(?:footnote|endnote)Reference\b/g)).toHaveLength(2);
		for (const path of ['footnotes', 'endnotes']) {
			const notes = await zip.file('word/' + path + '.xml')!.async('string');
			expect(notes).toContain('<w:delText>Old</w:delText>');
			expect(notes).toContain('<w:t>New</w:t>');
		}
		for (const [resolve, expected] of [
			[acceptAllRevisions, 'New'],
			[rejectAllRevisions, 'Old'],
		] as const) {
			const loaded = await loadDocx(result.bytes);
			const reviewed = await loadDocx(await loaded.save(resolve(loaded.model)));
			expect(visibleNotes(reviewed.model)).toEqual([
				expected + ' citation',
				expected + ' appendix',
			]);
		}
	},
);

it('does not pair edited references that have the same repeated context', async () => {
	const original = await fixture(
		['footnote', 3, 'First old', 'Matching source', ' has an older page.'],
		['footnote', 4, 'Second old', 'Matching source', ' has previous notes.'],
	);
	const revised = await fixture(
		['footnote', 8, 'First new', 'Matching source', ' has different information.'],
		['footnote', 9, 'Second new', 'Matching source', ' is an updated chapter.'],
	);
	const result = await compareDocuments(original, revised, COMPARE_OPTIONS);
	const zip = await JSZip.loadAsync(result.bytes);
	const body = await zip.file('word/document.xml')!.async('string');
	expect(body.match(/<w:footnoteReference\b/g)).toHaveLength(4);
});

it('does not guess edited table-note identities when the row structure differs', async () => {
	const before = await fixtureWithLayout(
		'table',
		['footnote', 3, 'Old citation', 'The research report', ' lists safety findings.'],
		['endnote', 4, 'Old appendix', 'The control group', ' has early results.'],
	);
	const after = await fixtureWithLayout(
		'table',
		['footnote', 11, 'New source', 'Other appendix'],
		['footnote', 9, 'New citation', 'The research report', ' is ready.'],
		['endnote', 8, 'New appendix', 'The control group', ' needs another sample.'],
	);
	const result = await compareDocuments(before, after, COMPARE_OPTIONS);
	const zip = await JSZip.loadAsync(result.bytes);
	const body = await zip.file('word/document.xml')!.async('string');
	expect(body.match(/<w:(?:footnote|endnote)Reference\b/g)).toHaveLength(5);
	for (const [resolve, expected] of [
		[acceptAllRevisions, ['New source', 'New citation', 'New appendix']],
		[rejectAllRevisions, ['Old citation', 'Old appendix']],
	] as const) {
		const loaded = await loadDocx(result.bytes);
		const reviewed = await loadDocx(await loaded.save(resolve(loaded.model)));
		expect(visibleNotes(reviewed.model)).toEqual(expected);
	}
});

async function addBodyParagraphs(bytes: Uint8Array, ...gaps: string[][]) {
	const zip = await JSZip.loadAsync(bytes);
	const path = 'word/document.xml';
	const body = await zip.file(path)!.async('string');
	let index = 0;
	zip.file(
		path,
		body.replace(/<w:p>|<w:sectPr\/>/g, (tag) => p(...(gaps[index++] ?? [])) + tag),
	);
	return zip.generateAsync({ type: 'uint8array' });
}

it.each([
	[false, false, false],
	[true, false, false],
	[false, true, false],
	[true, true, false],
	[false, true, true],
	[true, true, true],
] as const)(
	'keeps notes on edited paragraphs shifted by structural changes (reverse: %s, equal counts: %s, shared passage: %s)',
	async (reverse, sameCount, sameGap) => {
		const base = await addBodyParagraphs(
			await fixture(
				[
					'footnote',
					3,
					'Old citation',
					'This survey covers environmental research',
					' in a published report.',
				],
				['endnote', 4, 'Old appendix', 'Independent laboratory tests', ' confirm the findings.'],
			),
			['Project overview.'],
			sameGap ? [] : ['Interim assessment.'],
			sameCount
				? [
						...(sameGap ? ['Interim assessment.'] : []),
						'Omitted context from the draft.',
						'Signed conclusion.',
					]
				: ['Signed conclusion.'],
		);
		const edited = await addBodyParagraphs(
			await fixture(
				[
					'footnote',
					9,
					'New citation',
					'This survey includes vetted environmental research',
					' in a published report.',
				],
				['endnote', 8, 'New appendix', 'Independent laboratory tests', ' validate fresh samples.'],
			),
			['Project overview.', 'Background for current readers.'],
			sameGap ? [] : ['Interim assessment.'],
			sameCount
				? [...(sameGap ? ['Interim assessment.'] : []), 'Signed conclusion.']
				: ['Additional closing context.', 'Signed conclusion.'],
		);
		const result = await compareDocuments(
			reverse ? edited : base,
			reverse ? base : edited,
			COMPARE_OPTIONS,
		);
		expect(result.notCompared).not.toContain('notes');
		const zip = await JSZip.loadAsync(result.bytes);
		const body = await zip.file('word/document.xml')!.async('string');
		expect(body.match(/<w:(?:footnote|endnote)Reference\b/g)).toHaveLength(2);
		for (const [resolve, useRevised] of [
			[acceptAllRevisions, true],
			[rejectAllRevisions, false],
		] as const) {
			const loaded = await loadDocx(result.bytes);
			const reviewed = await loadDocx(await loaded.save(resolve(loaded.model)));
			const matchesEdited = useRevised !== reverse;
			expect(visibleNotes(reviewed.model)).toEqual(
				matchesEdited ? ['New citation', 'New appendix'] : ['Old citation', 'Old appendix'],
			);
			expect(texts(reviewed.model.blocks)).toEqual(
				texts((await loadDocx(matchesEdited ? edited : base)).model.blocks),
			);
		}
	},
);

it('does not guess a partial match when another shifted note in the same passage has no stable flank', async () => {
	const base = await addBodyParagraphs(
		await fixture(
			['footnote', 3, 'Old citation', 'The survey needs', ' a published field report.'],
			['endnote', 4, 'Old appendix', 'Independent laboratory tests', ' confirm the findings.'],
		),
		['Project overview.'],
		[],
		['Signed conclusion.'],
	);
	const edited = await addBodyParagraphs(
		await fixture(
			['footnote', 9, 'New citation', 'Our reviewers consulted', ' a published field report.'],
			['endnote', 8, 'New appendix', 'Sampling in May', ' yielded new observations.'],
		),
		['Project overview.', 'Background for current readers.'],
		[],
		['Signed conclusion.'],
	);
	const result = await compareDocuments(base, edited, COMPARE_OPTIONS);
	const zip = await JSZip.loadAsync(result.bytes);
	const body = await zip.file('word/document.xml')!.async('string');
	expect(body.match(/<w:(?:footnote|endnote)Reference\b/g)).toHaveLength(4);
});

it.each([false, true])(
	'does not pair shifted note references across a stable paragraph boundary (equal counts: %s)',
	async (sameCount) => {
		const original = await addBodyParagraphs(
			await fixture([
				'footnote',
				3,
				'Old citation',
				'Independent laboratory tests',
				' confirm the findings.',
			]),
			['Project overview.'],
			sameCount
				? ['Interim assessment.', 'Omitted context from the draft.', 'Signed conclusion.']
				: ['Interim assessment.', 'Signed conclusion.'],
		);
		const revised = await addBodyParagraphs(
			await fixture([
				'footnote',
				9,
				'New citation',
				'Independent laboratory tests',
				' validate fresh samples.',
			]),
			['Project overview.', 'Interim assessment.', 'New background.'],
			['Signed conclusion.'],
		);
		const result = await compareDocuments(original, revised, COMPARE_OPTIONS);
		const zip = await JSZip.loadAsync(result.bytes);
		const body = await zip.file('word/document.xml')!.async('string');
		expect(body.match(/<w:footnoteReference\b/g)).toHaveLength(2);
	},
);

it('keeps paired notes revised but still tracks a deleted note when compareFootnotes is off', async () => {
	const original = await fixture(
		['footnote', 3, 'Old citation', 'Reference one'],
		['endnote', 4, 'Removed appendix', 'Reference two'],
	);
	const revised = await fixture(['footnote', 8, 'New citation', 'Reference one']);
	const result = await compareDocuments(original, revised, {
		...COMPARE_OPTIONS,
		compareFootnotes: false,
	});
	expect(result.notCompared).toContain('notes');
	const zip = await JSZip.loadAsync(result.bytes);
	const footnotes = await zip.file('word/footnotes.xml')!.async('string');
	expect(footnotes).not.toMatch(/<w:(ins|del) /);
	expect(footnotes).toContain('New citation');
	expect(await zip.file('word/endnotes.xml')!.async('string')).toContain(
		'<w:delText>Removed appendix</w:delText>',
	);
	for (const [resolve, expected] of [
		[acceptAllRevisions, ['New citation']],
		[rejectAllRevisions, ['New citation', 'Removed appendix']],
	] as const) {
		const loaded = await loadDocx(result.bytes);
		const reloaded = await loadDocx(await loaded.save(resolve(loaded.model)));
		expect(visibleNotes(reloaded.model)).toEqual(expected);
	}
});
