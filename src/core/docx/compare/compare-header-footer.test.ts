import JSZip from 'jszip';
import { expect, it } from 'vitest';
import { fieldHyperlink } from '../hyperlink';
import { loadDocx } from '../parse';
import { acceptAllRevisions, listRevisions, rejectAllRevisions } from '../revision-commands';
import { COMPARE_OPTIONS, p, texts } from '../test-support/compare-docs';
import { compareDocuments } from './compare';

const W = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
const R = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
const P = 'http://schemas.openxmlformats.org/package/2006/relationships';
type Slot = readonly ['header' | 'footer', 'default' | 'first' | 'even', number, string];

async function packageWithStories(...sections: Slot[][]) {
	const zip = new JSZip();
	const parts = new Map<string, string>();
	const sectionXml = sections.map((slots) => {
		const refs = slots.map(([kind, slot, id, text]) => {
			const target = kind + id;
			const root = kind === 'header' ? 'hdr' : 'ftr';
			zip.file(
				'word/' + target + '.xml',
				'<w:' + root + ' xmlns:w="' + W + '">' + p(text) + '</w:' + root + '>',
			);
			parts.set(
				target,
				'<Relationship Id="' +
					target +
					'" Type="' +
					R +
					'/' +
					kind +
					'" Target="' +
					target +
					'.xml"/>',
			);
			return '<w:' + kind + 'Reference w:type="' + slot + '" r:id="' + target + '"/>';
		});
		return '<w:sectPr>' + refs.join('') + '</w:sectPr>';
	});
	const body = sectionXml
		.map((section, index) =>
			index < sectionXml.length - 1
				? '<w:p><w:pPr>' + section + '</w:pPr><w:r><w:t>Section break</w:t></w:r></w:p>'
				: p('Body') + section,
		)
		.join('');
	zip.file(
		'word/document.xml',
		'<w:document xmlns:w="' +
			W +
			'" xmlns:r="' +
			R +
			'"><w:body>' +
			body +
			'</w:body></w:document>',
	);
	zip.file(
		'word/_rels/document.xml.rels',
		'<Relationships xmlns="' + P + '">' + [...parts.values()].join('') + '</Relationships>',
	);
	return zip.generateAsync({ type: 'uint8array' });
}

it('compares header and footer text by section and slot even when part names differ', async () => {
	const a = await packageWithStories(
		[
			['header', 'default', 1, 'Original header'],
			['header', 'first', 2, 'Original first'],
			['footer', 'even', 1, 'Original footer'],
		],
		[['header', 'default', 3, 'Second original']],
	);
	const b = await packageWithStories(
		[
			['footer', 'even', 8, 'Updated footer'],
			['header', 'first', 9, 'Updated first'],
			['header', 'default', 10, 'Updated header'],
		],
		[['header', 'default', 11, 'Second updated']],
	);
	const result = await compareDocuments(a, b, COMPARE_OPTIONS);
	expect(result.notCompared).not.toContain('headersAndFooters');
	expect(listRevisions(result.model)).toHaveLength(8);
	const zip = await JSZip.loadAsync(result.bytes);
	for (const name of ['header10', 'header9', 'footer8', 'header11']) {
		const xml = await zip.file('word/' + name + '.xml')!.async('string');
		expect(xml).toMatch(/<w:ins w:id="\d+"/);
		expect(xml).toMatch(/<w:del w:id="\d+"/);
	}
	for (const [resolve, expected] of [
		[acceptAllRevisions, 'Updated'],
		[rejectAllRevisions, 'Original'],
	] as const) {
		const loaded = await loadDocx(result.bytes);
		const reloaded = await loadDocx(await loaded.save(resolve(loaded.model)));
		const [first, second] = reloaded.model.sections ?? [];
		expect(texts(first!.headers!.default!.blocks)).toEqual([expected + ' header']);
		expect(texts(first!.headers!.first!.blocks)).toEqual([expected + ' first']);
		expect(texts(first!.footers!.even!.blocks)).toEqual([expected + ' footer']);
		expect(texts(second!.headers!.default!.blocks)).toEqual(['Second ' + expected.toLowerCase()]);
		expect(listRevisions(reloaded.model)).toEqual([]);
	}
});

it('compares an unambiguous shared part once', async () => {
	const revised = await packageWithStories(
		[['header', 'default', 3, 'New header']],
		[['header', 'default', 3, 'New header']],
	);
	const shared = await packageWithStories(
		[['header', 'default', 1, 'Old header']],
		[['header', 'default', 1, 'Old header']],
	);
	const matched = await compareDocuments(shared, revised, COMPARE_OPTIONS);
	expect(matched.summary).toMatchObject({ insertions: 1, deletions: 1 });
	expect(matched.notCompared).not.toContain('headersAndFooters');
});

it('splits a changed shared plain story by the original part, preserving the other references', async () => {
	const split = await packageWithStories(
		[['header', 'default', 1, 'First header']],
		[['header', 'default', 2, 'Second header']],
		[['header', 'default', 2, 'Second header']],
		[],
	);
	const shared = await packageWithStories(
		[['header', 'default', 3, 'Updated header']],
		[['header', 'default', 3, 'Updated header']],
		[['header', 'default', 3, 'Updated header']],
		[],
	);
	const result = await compareDocuments(split, shared, COMPARE_OPTIONS);
	expect(result.notCompared).not.toContain('headersAndFooters');
	expect(result.summary).toMatchObject({ insertions: 2, deletions: 2 });

	for (const [resolve, expected] of [
		[acceptAllRevisions, ['Updated header', 'Updated header']],
		[rejectAllRevisions, ['First header', 'Second header']],
	] as const) {
		const loaded = await loadDocx(result.bytes);
		const reopened = await loadDocx(await loaded.save(resolve(loaded.model)));
		const [first, second, third, inherited] = reopened.model.sections!;
		expect(texts(first!.headers!.default!.blocks)).toEqual([expected[0]]);
		expect(texts(second!.headers!.default!.blocks)).toEqual([expected[1]]);
		expect(texts(third!.headers!.default!.blocks)).toEqual([expected[1]]);
		expect(first!.headers!.default!.partName).toBe('word/header3.xml');
		expect(second!.headers!.default!.partName).not.toBe(first!.headers!.default!.partName);
		expect(third!.headers!.default!.partName).toBe(second!.headers!.default!.partName);
		expect(inherited!.headers?.default).toBeUndefined();
		expect(listRevisions(reopened.model)).toEqual([]);
	}
});

it('splits a shared story whose parts have relationship sidecars', async () => {
	const split = await packageWithStories(
		[['header', 'default', 1, 'Old header']],
		[['header', 'default', 2, 'Other header']],
	);
	const shared = await JSZip.loadAsync(
		await packageWithStories(
			[['header', 'default', 3, 'New header']],
			[['header', 'default', 3, 'New header']],
		),
	);
	// The shared revised header has relationships of its own, which each copy keeps.
	shared.file(
		'word/_rels/header3.xml.rels',
		'<Relationships xmlns="' +
			P +
			'"><Relationship Id="link" Type="' +
			R +
			'/hyperlink" Target="https://example.com/" TargetMode="External"/></Relationships>',
	);
	const original = await JSZip.loadAsync(split);
	original.file('word/_rels/header2.xml.rels', '<Relationships xmlns="' + P + '"/>');
	const result = await compareDocuments(
		await original.generateAsync({ type: 'uint8array' }),
		await shared.generateAsync({ type: 'uint8array' }),
		COMPARE_OPTIONS,
	);
	expect(result.notCompared).not.toContain('headersAndFooters');
	const parts = result.model.sections!.map((section) => section.headers!.default!.partName!);
	expect(new Set(parts).size).toBe(2);
	const zip = await JSZip.loadAsync(result.bytes);
	for (const part of parts)
		expect(
			await zip.file(part.replace('word/', 'word/_rels/') + '.rels')!.async('string'),
		).toContain('https://example.com/');
	for (const [resolve, expected] of [
		[acceptAllRevisions, [['New header'], ['New header']]],
		[rejectAllRevisions, [['Old header'], ['Other header']]],
	] as const) {
		const loaded = await loadDocx(result.bytes);
		const reopened = await loadDocx(await loaded.save(resolve(loaded.model)));
		const sections = reopened.model.sections!;
		expect(sections.map((section) => texts(section.headers!.default!.blocks))).toEqual(expected);
	}
});

it('leaves unmatched slots unchanged and reports the omission', async () => {
	const a = await packageWithStories([['header', 'first', 1, 'Old first']]);
	const b = await packageWithStories([['header', 'even', 2, 'New even']]);
	const result = await compareDocuments(a, b, COMPARE_OPTIONS);
	expect(result.notCompared).toContain('headersAndFooters');
	expect(result.warnings).toEqual([expect.stringContaining('added, removed')]);
	expect(texts(result.model.sections![0]!.headers!.even!.blocks)).toEqual(['New even']);
	expect(listRevisions(result.model)).toEqual([]);
});

it('tracks an added or removed single-section default header and footer against an empty story', async () => {
	const populated = await packageWithStories([
		['header', 'default', 1, 'Header text'],
		['footer', 'default', 1, 'Footer text'],
	]);
	const base = await JSZip.loadAsync(await packageWithStories([]));
	// Preserve unreferenced package entries instead of overwriting them as we allocate a review part.
	base.file('word/HeaderCompare1.xml', 'unreferenced part');
	base.file('word/_rels/footerCompare1.xml.rels', 'unreferenced relationships');
	const empty = await base.generateAsync({ type: 'uint8array' });
	for (const [original, revised, deleted] of [
		[populated, empty, true],
		[empty, populated, false],
	] as const) {
		const result = await compareDocuments(original, revised, COMPARE_OPTIONS);
		expect(result.notCompared).not.toContain('headersAndFooters');
		const zip = await JSZip.loadAsync(result.bytes);
		if (deleted) {
			expect(await zip.file('word/HeaderCompare1.xml')!.async('string')).toBe('unreferenced part');
			expect(await zip.file('word/_rels/footerCompare1.xml.rels')!.async('string')).toBe(
				'unreferenced relationships',
			);
		}
		for (const kind of ['header', 'footer']) {
			const path = 'word/' + kind + (deleted ? 'Compare2' : '1') + '.xml';
			const xml = await zip.file(path)!.async('string');
			expect(xml).toContain(deleted ? '<w:del ' : '<w:ins ');
		}
		for (const [resolve, present] of [
			[acceptAllRevisions, !deleted],
			[rejectAllRevisions, deleted],
		] as const) {
			const loaded = await loadDocx(result.bytes);
			const reloaded = await loadDocx(await loaded.save(resolve(loaded.model)));
			expect(texts(reloaded.model.sections![0]!.headers!.default!.blocks)).toEqual([
				present ? 'Header text' : '',
			]);
			expect(texts(reloaded.model.sections![0]!.footers!.default!.blocks)).toEqual([
				present ? 'Footer text' : '',
			]);
			expect(listRevisions(reloaded.model)).toEqual([]);
		}
	}
});

async function withVariantModes(bytes: Uint8Array, first = true, even = true) {
	const zip = await JSZip.loadAsync(bytes);
	const document = await zip.file('word/document.xml')!.async('string');
	if (first)
		zip.file('word/document.xml', document.replaceAll('</w:sectPr>', '<w:titlePg/></w:sectPr>'));
	if (even)
		zip.file(
			'word/settings.xml',
			'<w:settings xmlns:w="' + W + '"><w:evenAndOddHeaders/></w:settings>',
		);
	return zip.generateAsync({ type: 'uint8array' });
}

it('tracks first and even story additions and deletions when both documents enable those page modes', async () => {
	const populated = await withVariantModes(
		await packageWithStories([
			['header', 'first', 1, 'First-page heading'],
			['header', 'even', 2, 'Even-page heading'],
			['footer', 'first', 1, 'First-page footer'],
			['footer', 'even', 2, 'Even-page footer'],
		]),
	);
	const empty = await withVariantModes(await packageWithStories([]));
	for (const [original, revised, deleted] of [
		[populated, empty, true],
		[empty, populated, false],
	] as const) {
		const result = await compareDocuments(original, revised, COMPARE_OPTIONS);
		expect(result.notCompared).not.toContain('headersAndFooters');
		const section = result.model.sections![0]!;
		const stories = [
			section.headers!.first!,
			section.headers!.even!,
			section.footers!.first!,
			section.footers!.even!,
		];
		expect(new Set(stories.map((story) => story.partName)).size).toBe(4);
		const zip = await JSZip.loadAsync(result.bytes);
		for (const story of stories) {
			const xml = await zip.file(story.partName!)!.async('string');
			expect(xml).toContain(deleted ? '<w:del ' : '<w:ins ');
		}
		for (const [resolve, present] of [
			[acceptAllRevisions, !deleted],
			[rejectAllRevisions, deleted],
		] as const) {
			const loaded = await loadDocx(result.bytes);
			const reloaded = await loadDocx(await loaded.save(resolve(loaded.model)));
			const current = reloaded.model.sections![0]!;
			expect(current.titlePage).toBe(true);
			expect(reloaded.model.evenAndOddHeaders).toBe(true);
			expect([
				texts(current.headers!.first!.blocks),
				texts(current.headers!.even!.blocks),
				texts(current.footers!.first!.blocks),
				texts(current.footers!.even!.blocks),
			]).toEqual(
				present
					? [
							['First-page heading'],
							['Even-page heading'],
							['First-page footer'],
							['Even-page footer'],
						]
					: [[''], [''], [''], ['']],
			);
			expect(listRevisions(reloaded.model)).toEqual([]);
		}
	}
});

it('does not materialize disabled page variants that cannot be paired', async () => {
	const original = await withVariantModes(
		await packageWithStories([['header', 'even', 4, 'Even-page heading']]),
	);
	const revised = await withVariantModes(await packageWithStories([]), true, false);
	const result = await compareDocuments(original, revised, COMPARE_OPTIONS);
	expect(result.notCompared).toContain('headersAndFooters');
	expect(result.model.sections![0]!.headers?.even).toBeUndefined();
});

it('does not synthesize a paired story if a multi-section slot has no inherited source', async () => {
	const original = await packageWithStories([], [['header', 'default', 2, 'Independent header']]);
	const revised = await packageWithStories([], []);
	const result = await compareDocuments(original, revised, COMPARE_OPTIONS);
	expect(result.notCompared).toContain('headersAndFooters');
	expect(result.model.sections?.[1]?.headers?.default).toBeUndefined();
	const zip = await JSZip.loadAsync(result.bytes);
	expect(Object.keys(zip.files).filter((name) => /^word\/header[^/]+\.xml$/u.test(name))).toEqual(
		[],
	);
	expect(listRevisions(result.model)).toEqual([]);
});

it('tracks linked plain header and footer overrides without changing unrelated or downstream links', async () => {
	const leading: Slot[] = [
		['header', 'default', 1, 'First header'],
		['header', 'even', 2, 'Even header'],
		['header', 'first', 4, 'First-page header'],
		['footer', 'default', 1, 'First footer'],
		['footer', 'even', 2, 'Even footer'],
	];
	const linked = await withVariantModes(await packageWithStories(leading, [], []));
	const independent = await withVariantModes(
		await packageWithStories(
			leading,
			[
				['header', 'default', 3, 'Override header'],
				['header', 'first', 5, 'Override first-page header'],
				['footer', 'even', 3, 'Override even footer'],
			],
			[],
		),
	);
	for (const relink of [false, true]) {
		const original = relink ? independent : linked;
		const revised = relink ? linked : independent;
		const result = await compareDocuments(original, revised, COMPARE_OPTIONS);
		expect(result.notCompared).not.toContain('headersAndFooters');
		expect(result.summary).toMatchObject({ insertions: 3, deletions: 3 });
		for (const [resolve, hasOverride] of [
			[acceptAllRevisions, !relink],
			[rejectAllRevisions, relink],
		] as const) {
			const loaded = await loadDocx(result.bytes);
			const reloaded = await loadDocx(await loaded.save(resolve(loaded.model)));
			const [first, second, third] = reloaded.model.sections!;
			expect(texts(first!.headers!.default!.blocks)).toEqual(['First header']);
			expect(texts(first!.footers!.even!.blocks)).toEqual(['Even footer']);
			expect(texts(first!.headers!.first!.blocks)).toEqual(['First-page header']);
			expect(second!.headers!.even).toBeUndefined();
			expect(second!.footers!.default).toBeUndefined();
			expect(texts(second!.headers!.default!.blocks)).toEqual([
				hasOverride ? 'Override header' : 'First header',
			]);
			expect(texts(second!.footers!.even!.blocks)).toEqual([
				hasOverride ? 'Override even footer' : 'Even footer',
			]);
			expect(texts(second!.headers!.first!.blocks)).toEqual([
				hasOverride ? 'Override first-page header' : 'First-page header',
			]);
			expect(third!.headers?.default).toBeUndefined();
			expect(third!.headers?.first).toBeUndefined();
			expect(third!.footers?.even).toBeUndefined();
			expect(listRevisions(reloaded.model)).toEqual([]);
		}
	}
});

async function linkedStoryFixture(
	first: Slot,
	second?: Slot,
	extraRelationship = false,
	flanks?: readonly [prefix: string, suffix: string],
	overrideFlanks = flanks,
	hrefForId = (id: number) => 'https://example.org/ref' + id,
) {
	const zip = await JSZip.loadAsync(await packageWithStories([first], second ? [second] : [], []));
	for (const slot of second ? [first, second] : [first]) {
		const [kind, , id, text] = slot;
		const nearby = second?.[2] === id ? overrideFlanks : flanks;
		const path = 'word/' + kind + id + '.xml';
		const root = kind === 'header' ? 'hdr' : 'ftr';
		const href = hrefForId(id);
		const plain = (value: string | undefined) =>
			value ? `<w:r><w:t xml:space="preserve">${value}</w:t></w:r>` : '';
		zip.file(
			path,
			`<w:${root} xmlns:w="${W}" xmlns:r="${R}"><w:p>${plain(nearby?.[0])}<w:hyperlink r:id="rId1" w:history="1"><w:r><w:t>${text}</w:t></w:r></w:hyperlink>${plain(nearby?.[1])}</w:p></w:${root}>`,
		);
		const extra = extraRelationship
			? `<Relationship Id="rId2" Type="${R}/hyperlink" Target="https://example.org/unrelated" TargetMode="External"/>`
			: '';
		zip.file(
			'word/_rels/' + kind + id + '.xml.rels',
			`<Relationships xmlns="${P}"><Relationship Id="rId1" Type="${R}/hyperlink" Target="${href}" TargetMode="External"/>${extra}</Relationships>`,
		);
	}
	return zip.generateAsync({ type: 'uint8array' });
}

const inlineFlanks = ['Review: ', ' (internal reference)'] as const;
const reviewLinkCases = [
	{ addedOverride: true, revisedLabel: 'Updated manual' },
	{ addedOverride: false, revisedLabel: 'Updated manual' },
	{ addedOverride: true, revisedLabel: 'Reference' },
];
it.each([
	...reviewLinkCases.map((test) => ({ ...test, kind: 'header' as const, inline: false })),
	...(['header', 'footer'] as const).flatMap((kind) =>
		reviewLinkCases.map((test) => ({ ...test, kind, inline: true })),
	),
])(
	'reviews one inherited hyperlink override: %j',
	async ({ addedOverride, revisedLabel, kind, inline }) => {
		const first = [kind, 'default', 1, 'Reference'] as const;
		const flanks = inline ? inlineFlanks : undefined;
		const linked = await linkedStoryFixture(first, undefined, false, flanks);
		const override = await linkedStoryFixture(
			first,
			[kind, 'default', 2, revisedLabel],
			false,
			flanks,
		);
		const [before, after] = addedOverride ? [linked, override] : [override, linked];
		const result = await compareDocuments(before, after, COMPARE_OPTIONS);
		expect(result.notCompared).not.toContain('headersAndFooters');
		expect(result.summary).toMatchObject({ insertions: 1, deletions: 1 });
		const slots = kind === 'header' ? 'headers' : 'footers';

		for (const [resolve, takeOverride] of [
			[acceptAllRevisions, addedOverride],
			[rejectAllRevisions, !addedOverride],
		] as const) {
			const load = await loadDocx(result.bytes);
			const reviewed = await loadDocx(await load.save(resolve(load.model)));
			const sections = reviewed.model.sections!;
			const firstBlock = sections[0]?.[slots]?.default?.blocks[0];
			const selected = sections[1]?.[slots]?.default?.blocks[0];
			expect(firstBlock?.type).toBe('paragraph');
			expect(selected?.type).toBe('paragraph');
			if (selected?.type !== 'paragraph' || firstBlock?.type !== 'paragraph')
				throw new Error('Expected header or footer paragraphs');
			const linkText = takeOverride ? revisedLabel : 'Reference';
			const href = 'https://example.org/ref' + (takeOverride ? 2 : 1);
			const linkRuns = selected.runs
				.filter((run) => run.text)
				.map(({ text, link, field }) => [
					text,
					link?.href ?? (field && fieldHyperlink(field.instr)?.href),
				]);
			expect(linkRuns).toEqual(
				flanks
					? [
							[flanks[0], undefined],
							[linkText, href],
							[flanks[1], undefined],
						]
					: [[linkText, href]],
			);
			expect(firstBlock.runs.find((run) => run.link)?.link?.href).toBe('https://example.org/ref1');
			expect(sections[2]?.[slots]?.default).toBeUndefined();
			expect(listRevisions(reviewed.model)).toEqual([]);
		}
	},
);

const plainLinkEdits = [
	{
		side: 'trailing',
		flanks: [inlineFlanks[0], ' (external reference)'],
		base: inlineFlanks,
		words: [['internal', 'external']],
	},
	{
		side: 'leading',
		flanks: ['Review pending: ', inlineFlanks[1]],
		base: inlineFlanks,
		words: [['', 'pending']],
	},
	{
		side: 'leading and trailing',
		base: ['Review current: ', inlineFlanks[1]],
		flanks: ['Review revised: ', ' (published reference)'],
		words: [
			['current', 'revised'],
			['internal', 'published'],
		],
	},
] as const;

it.each(
	plainLinkEdits.flatMap((edit) =>
		(['header', 'footer'] as const).flatMap((kind) =>
			[false, true].map((relink) => ({ edit, kind, relink })),
		),
	),
)(
	'tracks an inherited $kind link retarget and its $edit.side plain edit ($relink)',
	async ({ edit, kind, relink }) => {
		const first = [kind, 'default', 1, 'Reference'] as const;
		const linked = await linkedStoryFixture(first, undefined, false, edit.base);
		const explicit = await linkedStoryFixture(
			first,
			[kind, 'default', 2, 'Reference'],
			false,
			edit.base,
			edit.flanks,
		);
		const [before, after] = relink ? [explicit, linked] : [linked, explicit];
		const pairs = edit.words.map(([original, revised]) =>
			relink ? [revised, original] : [original, revised],
		);
		const result = await compareDocuments(before, after, COMPARE_OPTIONS);
		expect(result.notCompared).not.toContain('headersAndFooters');
		expect(result.summary).toMatchObject({
			insertions: 1 + pairs.filter(([, word]) => word).length,
			deletions: 1 + pairs.filter(([word]) => word).length,
		});

		const loaded = await loadDocx(result.bytes);
		const slots = kind === 'header' ? 'headers' : 'footers';
		const paragraph = loaded.model.sections?.[1]?.[slots]?.default?.blocks[0];
		if (paragraph?.type !== 'paragraph') throw new Error('Expected a compared story paragraph');
		const trackedWords = paragraph.runs
			.map((run) => [run.text.trim(), run.revision?.kind])
			.filter(
				([word]) => word && pairs.some((pair) => pair.some((candidate) => candidate === word)),
			);
		expect(trackedWords).toEqual(
			pairs.flatMap(([deleted, inserted]) => [
				...(deleted ? [[deleted, 'delete']] : []),
				...(inserted ? [[inserted, 'insert']] : []),
			]),
		);

		for (const [resolve, takeOverride] of [
			[acceptAllRevisions, !relink],
			[rejectAllRevisions, relink],
		] as const) {
			const reviewed = await loadDocx(await loaded.save(resolve(loaded.model)));
			const [firstSection, secondSection, thirdSection] = reviewed.model.sections ?? [];
			const firstParagraph = firstSection?.[slots]?.default?.blocks[0];
			const selected = secondSection?.[slots]?.default?.blocks[0];
			if (firstParagraph?.type !== 'paragraph' || selected?.type !== 'paragraph')
				throw new Error('Expected stories retained in first and second sections');
			const flanks = takeOverride ? edit.flanks : edit.base;
			expect(selected.runs.map((run) => run.text).join('')).toBe(
				flanks[0] + 'Reference' + flanks[1],
			);
			const link = selected.runs.find((run) => run.text === 'Reference');
			expect(link?.link?.href ?? (link?.field && fieldHyperlink(link.field.instr)?.href)).toBe(
				'https://example.org/ref' + (takeOverride ? 2 : 1),
			);
			expect(firstParagraph.runs.find((run) => run.link)?.link?.href).toBe(
				'https://example.org/ref1',
			);
			expect(thirdSection?.[slots]?.default).toBeUndefined();
			expect(listRevisions(reviewed.model)).toEqual([]);
		}
	},
);

/** Each section's effective default header: its text, each link written `[label](target)`. */
function effectiveHeaders(model: import('../model').DocumentModel): string[] {
	let last = '';
	return (model.sections ?? []).map((section) => {
		const blocks = section.headers?.default?.blocks;
		if (blocks)
			last = blocks
				.flatMap((block) =>
					block.type === 'paragraph'
						? [
								block.runs
									.map((run) => {
										const href =
											run.link?.href ?? (run.field && fieldHyperlink(run.field.instr)?.href);
										return href ? `[${run.text}](${href})` : run.text;
									})
									.join(''),
							]
						: [],
				)
				.join('|');
		return last;
	});
}

/** Accepting gives the revised headers and rejecting the original ones, all compared. */
async function expectHeadersResolve(before: Uint8Array, revised: Uint8Array, options = {}) {
	const result = await compareDocuments(before, revised, { ...COMPARE_OPTIONS, ...options });
	expect(result.notCompared).not.toContain('headersAndFooters');
	expect(listRevisions(result.model).length).toBeGreaterThan(0);
	const loaded = await loadDocx(result.bytes);
	for (const [resolve, expected] of [
		[acceptAllRevisions, revised],
		[rejectAllRevisions, before],
	] as const) {
		const reviewed = await loadDocx(await loaded.save(resolve(loaded.model)));
		expect(effectiveHeaders(reviewed.model)).toEqual(
			effectiveHeaders((await loadDocx(expected)).model),
		);
	}
}

it.each([
	{
		label: 'Updated manual',
		leading: 'Review: ',
		trailing: ' (external reference)',
		stable: false,
	},
	{
		label: 'Reference',
		leading: 'Updated review: ',
		trailing: ' (external reference)',
		stable: false,
	},
	{ label: 'Reference', leading: 'Review: ', trailing: '', stable: false },
	{ label: 'Reference', leading: 'Different memo: ', trailing: inlineFlanks[1], stable: true },
])(
	'compares an inherited link override with a less certain text match: %j',
	async ({ label, leading, trailing, stable }) => {
		const first = ['header', 'default', 1, 'Reference'] as const;
		const href = stable ? () => 'https://example.org/stable' : undefined;
		const before = await linkedStoryFixture(
			first,
			undefined,
			false,
			inlineFlanks,
			inlineFlanks,
			href,
		);
		const revised = await linkedStoryFixture(
			first,
			['header', 'default', 2, label],
			false,
			inlineFlanks,
			[leading, trailing],
			href,
		);
		await expectHeadersResolve(before, revised);
	},
);

const bothStableFlanks = plainLinkEdits[2];
const stableLinkEdits = [
	{
		side: 'leading',
		flanks: [bothStableFlanks.flanks[0], bothStableFlanks.base[1]],
		words: [bothStableFlanks.words[0]],
	},
	{
		side: 'trailing',
		flanks: [bothStableFlanks.base[0], bothStableFlanks.flanks[1]],
		words: [bothStableFlanks.words[1]],
	},
	{ side: 'both', flanks: bothStableFlanks.flanks, words: bothStableFlanks.words },
] as const;

it.each(
	stableLinkEdits.flatMap((edit) =>
		(['header', 'footer'] as const).flatMap((kind) =>
			[false, true].map((relink) => ({ edit, kind, relink })),
		),
	),
)(
	'keeps the link interactive while tracking nearby $kind text ($edit.side, relink: $relink)',
	async ({ edit, kind, relink }) => {
		const first = [kind, 'default', 1, 'Reference'] as const;
		const second = [kind, 'default', 2, 'Reference'] as const;
		const { base } = bothStableFlanks;
		const { flanks, words } = edit;
		const href = 'https://example.org/stable';
		const linked = await linkedStoryFixture(first, undefined, false, base, base, () => href);
		const explicit = await linkedStoryFixture(first, second, false, base, flanks, () => href);
		const [before, after] = relink ? [explicit, linked] : [linked, explicit];
		const result = await compareDocuments(before, after, COMPARE_OPTIONS);
		expect(result.notCompared).not.toContain('headersAndFooters');
		expect(result.summary).toMatchObject({ insertions: words.length, deletions: words.length });
		const loaded = await loadDocx(result.bytes);
		const slots = kind === 'header' ? 'headers' : 'footers';
		const paragraph = loaded.model.sections?.[1]?.[slots]?.default?.blocks[0];
		if (paragraph?.type !== 'paragraph') throw new Error('Expected a compared story paragraph');
		const linkRuns = paragraph.runs.filter((run) => run.link);
		expect(linkRuns).toHaveLength(1);
		expect(linkRuns[0]).toMatchObject({ text: 'Reference', link: { href } });
		expect(linkRuns[0]?.revision).toBeUndefined();
		expect(paragraph.runs.some((run) => run.fieldCode || run.fieldChar)).toBe(false);
		expect(
			paragraph.runs.filter((run) => run.revision).map((run) => [run.revision?.kind, run.text]),
		).toEqual(
			words.flatMap(([oldWord, newWord]) => [
				['delete', relink ? newWord : oldWord],
				['insert', relink ? oldWord : newWord],
			]),
		);
		for (const [resolve, expected] of [
			[acceptAllRevisions, relink ? base : flanks],
			[rejectAllRevisions, relink ? flanks : base],
		] as const) {
			const reviewed = await loadDocx(await loaded.save(resolve(loaded.model)));
			const selected = reviewed.model.sections?.[1]?.[slots]?.default?.blocks[0];
			if (selected?.type !== 'paragraph') throw new Error('Expected the compared story to remain');
			expect(selected.runs.map((run) => run.text).join('')).toBe(
				expected[0] + 'Reference' + expected[1],
			);
			expect(selected.runs.filter((run) => run.link).map((run) => run.link?.href)).toEqual([href]);
			expect(reviewed.model.sections?.[2]?.[slots]?.default).toBeUndefined();
			expect(listRevisions(reviewed.model)).toEqual([]);
		}
	},
);

it.each([false, true])(
	'compares neighbouring two-flank edits at character granularity (stable link: %s)',
	async (sameHref) => {
		const first = ['header', 'default', 1, 'Reference'] as const;
		const { base, flanks } = plainLinkEdits[2];
		const hrefForId = sameHref ? () => 'https://example.org/stable' : undefined;
		const before = await linkedStoryFixture(first, undefined, false, base, base, hrefForId);
		const revised = await linkedStoryFixture(
			first,
			['header', 'default', 2, 'Reference'],
			false,
			base,
			flanks,
			hrefForId,
		);
		await expectHeadersResolve(before, revised, { granularity: 'character' });
	},
);

it('compares an inherited hyperlink override with extra relationships', async () => {
	const first = ['header', 'default', 1, 'Reference'] as const;
	const before = await linkedStoryFixture(first);
	const revised = await linkedStoryFixture(first, ['header', 'default', 2, 'Updated manual'], true);
	await expectHeadersResolve(before, revised);
});

it('keeps the revised headers and footers untracked when compareHeaders is off', async () => {
	const a = await packageWithStories([
		['header', 'default', 1, 'Original header'],
		['footer', 'default', 2, 'Original footer'],
	]);
	const b = await packageWithStories([
		['header', 'default', 3, 'Updated header'],
		['footer', 'default', 4, 'Updated footer'],
	]);
	const result = await compareDocuments(a, b, { ...COMPARE_OPTIONS, compareHeaders: false });
	expect(result.notCompared).toContain('headersAndFooters');
	expect(listRevisions(result.model)).toEqual([]);
	const [section] = result.model.sections ?? [];
	expect(texts(section!.headers!.default!.blocks)).toEqual(['Updated header']);
	expect(texts(section!.footers!.default!.blocks)).toEqual(['Updated footer']);
	const compared = await compareDocuments(a, b, COMPARE_OPTIONS);
	expect(compared.notCompared).not.toContain('headersAndFooters');
	expect(listRevisions(compared.model)).toHaveLength(4);
});
