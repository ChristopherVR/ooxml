import JSZip from 'jszip';
import { readFile } from 'node:fs/promises';
import { join } from 'node:path';
import { describe, expect, it, vi } from 'vitest';
import type { DocumentModel } from '../model';
import { loadDocx } from '../parse';
import { acceptAllRevisions, listRevisions, rejectAllRevisions } from '../revision-commands';
import { bodyText, COMPARE_OPTIONS, docx, p } from '../test-support/compare-docs';
import { acceptForComparison, compareDocuments } from './compare';
import { revisionSpans } from './spans';

const OPTIONS = COMPARE_OPTIONS;

/** A paragraph id whose next save the writer refuses, as it does runs it cannot split. */
const refusal = vi.hoisted(() => ({ paragraph: undefined as string | undefined }));
vi.mock('../parse', async (importOriginal) => {
	const actual = await importOriginal<typeof import('../parse')>();
	return {
		...actual,
		loadDocx: async (...args: Parameters<typeof actual.loadDocx>) => {
			const loaded = await actual.loadDocx(...args);
			const save = loaded.save;
			return {
				...loaded,
				save: (...saveArgs: Parameters<typeof save>) => {
					const id = refusal.paragraph;
					if (id && saveArgs[0]?.blocks.some((block) => block.id === id)) {
						refusal.paragraph = undefined;
						throw new Error(`Cannot edit paragraph ${id}: runs carry formatting it cannot split.`);
					}
					return save(...saveArgs);
				},
			};
		},
	};
});

describe('compareDocuments', () => {
	it('records nothing for identical documents and lists what it never compares', async () => {
		const bytes = await docx(p('Same text.', 'Second.'));
		const result = await compareDocuments(bytes, bytes, OPTIONS);
		expect(result.summary).toEqual({ insertions: 0, deletions: 0, formatChanges: 0 });
		expect(listRevisions(result.model)).toEqual([]);
		expect(result.notCompared).toEqual([]);
	});

	it('marks changed words, stamps the author and date and numbers ids as decimals', async () => {
		const result = await compareDocuments(
			await docx(p('One two three.')),
			await docx(p('One 2 three.')),
			OPTIONS,
		);
		expect(revisionSpans(result.model)).toEqual([
			{ kind: 'unchanged', text: 'One ' },
			{ kind: 'delete', text: 'two' },
			{ kind: 'insert', text: '2' },
			{ kind: 'unchanged', text: ' three.¶' },
		]);
		const revisions = listRevisions(result.model);
		expect(revisions.map((entry) => entry.author)).toEqual(['Compare Author', 'Compare Author']);
		expect(revisions.every((entry) => entry.date === '2026-01-01T00:00:00Z')).toBe(true);
		expect(revisions.every((entry) => /^\d+$/.test(entry.id))).toBe(true);
		expect(new Set(revisions.map((entry) => entry.id)).size).toBe(2);
		expect(result.summary).toEqual({ insertions: 1, deletions: 1, formatChanges: 0 });
		const xml = await (
			await JSZip.loadAsync(result.bytes)
		)
			.file('word/document.xml')!
			.async('string');
		expect(xml).toContain('<w:delText>two</w:delText>');
	});

	it('marks only the changed letters at character granularity', async () => {
		const result = await compareDocuments(await docx(p('colour')), await docx(p('color')), {
			...OPTIONS,
			granularity: 'character',
		});
		expect(revisionSpans(result.model)).toEqual([
			{ kind: 'unchanged', text: 'colo' },
			{ kind: 'delete', text: 'u' },
			{ kind: 'unchanged', text: 'r¶' },
		]);
	});

	it('shows a paragraph added at the end by marking the previous mark, as Word does', async () => {
		const result = await compareDocuments(
			await docx(p('Kept.')),
			await docx(p('Kept.', 'Added.')),
			OPTIONS,
		);
		expect(revisionSpans(result.model)).toEqual([
			{ kind: 'unchanged', text: 'Kept.' },
			{ kind: 'insert', text: '¶Added.' },
			{ kind: 'unchanged', text: '¶' },
		]);
	});

	it('shows a deleted middle paragraph with its own mark', async () => {
		const result = await compareDocuments(
			await docx(p('First.', 'Gone.', 'Last.')),
			await docx(p('First.', 'Last.')),
			OPTIONS,
		);
		expect(revisionSpans(result.model)).toEqual([
			{ kind: 'unchanged', text: 'First.¶' },
			{ kind: 'delete', text: 'Gone.¶' },
			{ kind: 'unchanged', text: 'Last.¶' },
		]);
	});

	it('records a formatting change of unchanged text with the original properties', async () => {
		const result = await compareDocuments(
			await docx('<w:p><w:r><w:t>Plain</w:t></w:r></w:p>'),
			await docx('<w:p><w:r><w:rPr><w:b/><w:i/></w:rPr><w:t>Plain</w:t></w:r></w:p>'),
			OPTIONS,
		);
		const [entry] = listRevisions(result.model);
		expect(entry).toMatchObject({ kind: 'formatChange', author: 'Compare Author' });
		const xml = await (
			await JSZip.loadAsync(result.bytes)
		)
			.file('word/document.xml')!
			.async('string');
		expect(xml).toMatch(/<w:b\/><w:i\/><w:rPrChange [^>]*><w:rPr\/><\/w:rPrChange>/);
		const off = await compareDocuments(
			await docx('<w:p><w:r><w:t>Plain</w:t></w:r></w:p>'),
			await docx('<w:p><w:r><w:rPr><w:b/></w:rPr><w:t>Plain</w:t></w:r></w:p>'),
			{ ...OPTIONS, compareFormatting: false },
		);
		expect(listRevisions(off.model)).toEqual([]);
	});

	it('compares field codes whole, never splitting them', async () => {
		const field = (instr: string) =>
			`<w:r><w:fldChar w:fldCharType="begin"/></w:r><w:r><w:instrText>${instr}</w:instrText></w:r><w:r><w:fldChar w:fldCharType="separate"/></w:r><w:r><w:t>1</w:t></w:r><w:r><w:fldChar w:fldCharType="end"/></w:r>`;
		const result = await compareDocuments(
			await docx(`<w:p><w:r><w:t xml:space="preserve">Page </w:t></w:r>${field(' PAGE ')}</w:p>`),
			await docx(
				`<w:p><w:r><w:t xml:space="preserve">Page </w:t></w:r>${field(' NUMPAGES ')}</w:p>`,
			),
			OPTIONS,
		);
		expect(revisionSpans(result.model)).toEqual([{ kind: 'unchanged', text: 'Page 1¶' }]);
		const paragraph = result.model.blocks[0]!;
		if (paragraph.type !== 'paragraph') throw new Error('expected a paragraph');
		const codes = paragraph.runs.filter((run) => run.fieldCode !== undefined);
		expect(codes.map((run) => [run.fieldCode?.trim(), run.revision?.kind])).toEqual([
			['PAGE', 'delete'],
			['NUMPAGES', 'insert'],
		]);
	});

	it('accepts the tracked changes of both documents before comparing', async () => {
		const tracked = await docx(
			'<w:p><w:r><w:t xml:space="preserve">A </w:t></w:r><w:ins w:id="1" w:author="X"><w:r><w:t>new</w:t></w:r></w:ins><w:del w:id="2" w:author="X"><w:r><w:delText>old</w:delText></w:r></w:del></w:p>',
		);
		const result = await compareDocuments(tracked, await docx(p('A new')), OPTIONS);
		expect(listRevisions(result.model)).toEqual([]);
	});

	it('keeps a tracked mark that cannot be accepted instead of failing', () => {
		const model: DocumentModel = {
			blocks: [
				{
					type: 'paragraph',
					id: 'last',
					runs: [{ text: 'End' }],
					markRevision: { id: '1', kind: 'delete', author: 'X' },
				},
			],
			page: {
				width: 816,
				height: 1056,
				marginTop: 0,
				marginRight: 0,
				marginBottom: 0,
				marginLeft: 0,
			},
			warnings: [],
		};
		const warnings: string[] = [];
		const accepted = acceptForComparison(model, warnings);
		expect(listRevisions(accepted)).toEqual([]);
		expect(bodyText(accepted)).toEqual(['End']);
		expect(warnings).toHaveLength(1);
	});

	it('compares word by word runs with unmodelled formatting beside fields and equations', async () => {
		const corpus = join(__dirname, '..', '__fixtures__', 'word-corpus');
		const [original, revisedBytes] = await Promise.all([
			readFile(join(corpus, '13-equation-shapes.docx')),
			readFile(join(corpus, '09-fields-toc.docx')),
		]);
		const zip = await JSZip.loadAsync(revisedBytes);
		const xml = await zip.file('word/document.xml')!.async('string');
		zip.file('word/document.xml', xml.replaceAll('<w:rPr><w:noProof/>', '<w:rPr><w:outline/>'));
		const revised = await zip.generateAsync({ type: 'uint8array' });
		const result = await compareDocuments(original, revised, OPTIONS);
		expect(result.warnings.join(' ')).not.toContain('shown inserted whole');
		const warnings: string[] = [];
		expect(bodyText(acceptAllRevisions(result.model))).toEqual(
			bodyText(acceptForComparison((await loadDocx(revised)).model, warnings)),
		);
		expect(bodyText(rejectAllRevisions(result.model))).toEqual(
			bodyText(acceptForComparison((await loadDocx(original)).model, warnings)),
		);
	});

	it('shows a paragraph whose runs the writer cannot split inserted whole', async () => {
		const corpus = join(__dirname, '..', '__fixtures__', 'word-corpus');
		const [original, revisedBytes] = await Promise.all([
			readFile(join(corpus, '13-equation-shapes.docx')),
			readFile(join(corpus, '09-fields-toc.docx')),
		]);
		const zip = await JSZip.loadAsync(revisedBytes);
		const xml = await zip.file('word/document.xml')!.async('string');
		zip.file('word/document.xml', xml.replaceAll('<w:rPr><w:noProof/>', '<w:rPr><w:outline/>'));
		const revised = await zip.generateAsync({ type: 'uint8array' });
		// The writer now splits these runs (they lose nothing: fix/opaque-runs-beside-objects): the
		// refusal it still makes for runs it cannot split is staged on the first text paragraph.
		const first = (await loadDocx(revised)).model.blocks.find(
			(block) => block.type === 'paragraph' && block.runs.some((run) => run.text.trim()),
		);
		refusal.paragraph = first?.id;
		const result = await compareDocuments(original, revised, OPTIONS);
		expect(refusal.paragraph).toBeUndefined();
		expect(result.warnings.join(' ')).toContain('shown inserted whole');
		const warnings: string[] = [];
		expect(bodyText(acceptAllRevisions(result.model))).toEqual(
			bodyText(acceptForComparison((await loadDocx(revised)).model, warnings)),
		);
		expect(bodyText(rejectAllRevisions(result.model))).toEqual(
			bodyText(acceptForComparison((await loadDocx(original)).model, warnings)),
		);
		const last = result.model.blocks.at(-1);
		expect(last?.type === 'paragraph' && last.markRevision).toBeFalsy();
	});

	it('rejecting every change gives the original back and accepting gives the revised', async () => {
		const fixtures = join(__dirname, '..', '__fixtures__', 'compare');
		for (const name of [
			'words',
			'format',
			'tracked',
			'chars',
			'table',
			'split',
			'repeat',
			'lastdel',
		]) {
			const [original, revised] = await Promise.all([
				readFile(join(fixtures, `${name}-original.docx`)),
				readFile(join(fixtures, `${name}-revised.docx`)),
			]);
			const result = await compareDocuments(original, revised, {
				...OPTIONS,
				granularity: name === 'chars' ? 'character' : 'word',
			});
			const warnings: string[] = [];
			const expectedOriginal = acceptForComparison((await loadDocx(original)).model, warnings);
			const expectedRevised = acceptForComparison((await loadDocx(revised)).model, warnings);
			expect(bodyText(rejectAllRevisions(result.model)), name).toEqual(bodyText(expectedOriginal));
			expect(bodyText(acceptAllRevisions(result.model)), name).toEqual(bodyText(expectedRevised));
		}
	});
});

it('tracks aligned paragraph formatting and restores it after a save and reject', async () => {
	const paragraph = (text: string, properties: string) =>
		'<w:p><w:pPr>' + properties + '</w:pPr><w:r><w:t>' + text + '</w:t></w:r></w:p>';
	const original = await docx(
		paragraph(
			'First version',
			'<w:spacing w:after="120"/><w:ind w:left="360"/><w:jc w:val="left"/>',
		),
	);
	const revised = await docx(
		paragraph(
			'Second version',
			'<w:spacing w:after="240"/><w:ind w:left="720"/><w:jc w:val="right"/>',
		),
	);
	const result = await compareDocuments(original, revised, OPTIONS);
	expect(result.notCompared).not.toContain('paragraphFormatting');
	expect(listRevisions(result.model)).toEqual(
		expect.arrayContaining([expect.objectContaining({ kind: 'paragraphChange' })]),
	);
	const zip = await JSZip.loadAsync(result.bytes);
	const xml = await zip.file('word/document.xml')!.async('string');
	expect(xml).toMatch(/<w:pPrChange[^>]*><w:pPr[^>]*><w:spacing w:after="120"\/>/);
	for (const [resolve, text, align, after, indent] of [
		[acceptAllRevisions, 'Second version', 'right', 240, 720],
		[rejectAllRevisions, 'First version', 'left', 120, 360],
	] as const) {
		const loaded = await loadDocx(result.bytes);
		const reloaded = await loadDocx(await loaded.save(resolve(loaded.model)));
		expect(bodyText(reloaded.model)).toEqual([text]);
		expect(reloaded.model.blocks[0]).toMatchObject({
			align,
			spacingAfterTwips: after,
			indentLeftTwips: indent,
		});
		expect(listRevisions(reloaded.model)).toEqual([]);
	}
	const off = await compareDocuments(original, revised, { ...OPTIONS, compareFormatting: false });
	expect(off.notCompared).toContain('paragraphFormatting');
	expect(listRevisions(off.model).some((rev) => rev.kind === 'paragraphChange')).toBe(false);
});

it('reports omitted paragraph formatting rather than restoring an unrelated list', async () => {
	const original = await docx(
		'<w:p><w:pPr><w:numPr><w:ilvl w:val="0"/><w:numId w:val="42"/></w:numPr></w:pPr><w:r><w:t>Item</w:t></w:r></w:p>',
	);
	const revised = await docx(p('Item'));
	const result = await compareDocuments(original, revised, OPTIONS);
	expect(result.notCompared).toContain('paragraphFormatting');
	expect(result.warnings).toEqual([expect.stringContaining('cannot be restored safely')]);
	expect(listRevisions(result.model)).toEqual([]);
});

it('tracks paired page setup and restores the original on rejection', async () => {
	const section = async (top: number, orientation: 'portrait' | 'landscape') => {
		const zip = await JSZip.loadAsync(await docx(p('Body')));
		const part = zip.file('word/document.xml')!;
		const xml = await part.async('string');
		zip.file(
			'word/document.xml',
			xml.replace(
				'<w:sectPr/>',
				'<w:sectPr><w:pgSz w:w="12240" w:h="15840" w:orient="' +
					orientation +
					'"/><w:pgMar w:top="' +
					top +
					'" w:right="1440" w:bottom="1440" w:left="1440"/></w:sectPr>',
			),
		);
		return zip.generateAsync({ type: 'uint8array' });
	};
	const result = await compareDocuments(
		await section(960, 'portrait'),
		await section(1440, 'landscape'),
		OPTIONS,
	);
	expect(result.notCompared).not.toContain('sections');
	expect(listRevisions(result.model)).toEqual([expect.objectContaining({ kind: 'sectionChange' })]);
	const zip = await JSZip.loadAsync(result.bytes);
	expect(await zip.file('word/document.xml')!.async('string')).toMatch(
		/<w:sectPrChange[^>]*>[\s\S]*?w:top="960"/,
	);
	for (const [resolve, margin, orientation] of [
		[acceptAllRevisions, 1440, 'landscape'],
		[rejectAllRevisions, 960, 'portrait'],
	] as const) {
		const loaded = await loadDocx(result.bytes);
		const reloaded = await loadDocx(await loaded.save(resolve(loaded.model)));
		expect(reloaded.model.sections?.[0]).toMatchObject({ marginTopTwips: margin, orientation });
		expect(listRevisions(reloaded.model)).toEqual([]);
	}
});

it('tracks paired table, row and cell properties and restores their original values', async () => {
	const table = (width: number, height: number, fill: string) =>
		docx(
			'<w:tbl><w:tblPr><w:tblW w:w="' +
				width +
				'" w:type="dxa"/></w:tblPr>' +
				'<w:tblGrid><w:gridCol w:w="3000"/></w:tblGrid><w:tr><w:trPr><w:trHeight w:val="' +
				height +
				'" w:hRule="atLeast"/></w:trPr><w:tc><w:tcPr><w:shd w:val="clear" w:fill="' +
				fill +
				'"/></w:tcPr>' +
				p('Cell') +
				'</w:tc></w:tr></w:tbl>' +
				p('After'),
		);
	const result = await compareDocuments(
		await table(2000, 300, 'FF0000'),
		await table(2500, 450, '00FF00'),
		OPTIONS,
	);
	expect(result.notCompared).not.toContain('tableFormatting');
	const zip = await JSZip.loadAsync(result.bytes);
	const xml = await zip.file('word/document.xml')!.async('string');
	for (const name of ['tblPrChange', 'trPrChange', 'tcPrChange'])
		expect(xml).toContain('<w:' + name);
	for (const [resolve, width, height, fill] of [
		[acceptAllRevisions, 2500, 450, '00FF00'],
		[rejectAllRevisions, 2000, 300, 'FF0000'],
	] as const) {
		const loaded = await loadDocx(result.bytes);
		const reloaded = await loadDocx(await loaded.save(resolve(loaded.model)));
		const block = reloaded.model.blocks[0];
		expect(block).toMatchObject({
			type: 'table',
			widthTwips: width,
			rowProperties: [expect.objectContaining({ heightTwips: height })],
			rows: [[expect.objectContaining({ shadingFill: '#' + fill })]],
		});
		expect(listRevisions(reloaded.model)).toEqual([]);
	}
});

it('records a unique whole paragraph move as linked Word move ranges', async () => {
	const original = await docx(p('First.', 'Relocated passage.', 'Second.', 'Third.', 'Last.'));
	const revised = await docx(p('First.', 'Second.', 'Third.', 'Relocated passage.', 'Last.'));
	const result = await compareDocuments(original, revised, OPTIONS);
	const zip = await JSZip.loadAsync(result.bytes);
	const xml = await zip.file('word/document.xml')!.async('string');
	for (const name of [
		'moveFromRangeStart',
		'moveFrom',
		'moveFromRangeEnd',
		'moveToRangeStart',
		'moveTo',
		'moveToRangeEnd',
	])
		expect(xml).toContain('<w:' + name + ' ');
	const moves = listRevisions(result.model).filter(
		(entry) => entry.kind === 'moveFrom' || entry.kind === 'moveTo',
	);
	expect(moves).toEqual(
		expect.arrayContaining([
			expect.objectContaining({ kind: 'moveFrom' }),
			expect.objectContaining({ kind: 'moveTo' }),
		]),
	);
	expect(new Set(moves.map((entry) => entry.move?.name)).size).toBe(1);
	for (const [resolve, position] of [
		[acceptAllRevisions, 3],
		[rejectAllRevisions, 1],
	] as const) {
		const loaded = await loadDocx(result.bytes);
		const reloaded = await loadDocx(await loaded.save(resolve(loaded.model)));
		expect(bodyText(reloaded.model).indexOf('Relocated passage.')).toBe(position);
		expect(bodyText(reloaded.model)).toHaveLength(5);
		expect(listRevisions(reloaded.model)).toEqual([]);
	}
});

it.each([
	['first to last', [1, 2, 3, 0], 0],
	['last to first', [3, 0, 1, 2], 3],
	['swap the last two', [0, 1, 3, 2], 2],
])(
	'records a single boundary move (%s) with a separate paragraph break',
	async (_, order, moved) => {
		const text = [
			'A longer introductory passage tells the reader what this report covers.',
			'Brief note for our reviewers.',
			'The next section explains several expected changes in detail.',
			'The conclusion summarizes the specific reporting requirements for this release.',
		];
		const expected = order.map((index) => text[index]!);
		const result = await compareDocuments(
			await docx(p(...text)),
			await docx(p(...expected)),
			OPTIONS,
		);
		const xml = await (
			await JSZip.loadAsync(result.bytes)
		)
			.file('word/document.xml')!
			.async('string');
		expect(xml.match(/<w:moveFromRangeStart\b/g)).toHaveLength(1);
		expect(xml.match(/<w:moveToRangeStart\b/g)).toHaveLength(1);
		expect(xml).toMatch(/<w:moveFrom [^>]+><w:r><w:t>[^<]+<\/w:t>/);
		expect(
			result.model.blocks.filter(
				(block) =>
					block.type === 'paragraph' &&
					block.runs.map((run) => run.text).join('') === text[moved] &&
					block.runs.some((run) => run.revision?.move),
			),
		).toHaveLength(2);
		// Native Word uses ordinary paragraph-mark revisions when the range touches the last paragraph.
		expect(
			result.model.blocks.some(
				(block) => block.type === 'paragraph' && block.markRevision?.kind === 'delete',
			),
		).toBe(true);
		expect(
			result.model.blocks.some(
				(block) => block.type === 'paragraph' && block.markRevision?.kind === 'insert',
			),
		).toBe(true);
		const loaded = await loadDocx(result.bytes);
		for (const [resolve, wanted] of [
			[acceptAllRevisions, expected],
			[rejectAllRevisions, text],
		] as const) {
			const resolved = await loadDocx(await loaded.save(resolve(loaded.model)));
			expect(bodyText(resolved.model)).toEqual(wanted);
			expect(listRevisions(resolved.model)).toEqual([]);
		}
	},
);

it('does not infer a boundary move alongside an unrelated paragraph edit', async () => {
	const oldText = [
		'An introductory passage tells the reader what this report covers.',
		'A short note for our reviewers.',
		'The conclusion explains which records will appear in the report.',
	];
	const newText = ['An updated note for our reviewers.', oldText[2]!, oldText[0]!];
	const result = await compareDocuments(
		await docx(p(...oldText)),
		await docx(p(...newText)),
		OPTIONS,
	);
	expect(listRevisions(result.model).some((revision) => revision.move)).toBe(false);
	const loaded = await loadDocx(result.bytes);
	for (const [resolve, wanted] of [
		[acceptAllRevisions, newText],
		[rejectAllRevisions, oldText],
	] as const) {
		const resolved = await loadDocx(await loaded.save(resolve(loaded.model)));
		expect(bodyText(resolved.model)).toEqual(wanted);
	}
});

it('reports moves compared only when every moved paragraph is recorded as a move', async () => {
	const original = await docx(p('First.', 'Relocated passage here.', 'Second.', 'Third.', 'Last.'));
	const revised = await docx(p('First.', 'Second.', 'Third.', 'Relocated passage here.', 'Last.'));
	const moved = await compareDocuments(original, revised, OPTIONS);
	expect(moved.notCompared).not.toContain('moves');
	expect(listRevisions(moved.model).some((entry) => entry.kind === 'moveTo')).toBe(true);

	const off = await compareDocuments(original, revised, { ...OPTIONS, compareMoves: false });
	expect(off.notCompared).toContain('moves');
	expect(listRevisions(off.model).map((entry) => entry.kind)).not.toContain('moveFrom');
	for (const [resolve, expected] of [
		[acceptAllRevisions, ['First.', 'Second.', 'Third.', 'Relocated passage here.', 'Last.']],
		[rejectAllRevisions, ['First.', 'Relocated passage here.', 'Second.', 'Third.', 'Last.']],
	] as const) {
		const loaded = await loadDocx(off.bytes);
		const reloaded = await loadDocx(await loaded.save(resolve(loaded.model)));
		expect(bodyText(reloaded.model)).toEqual(expected);
	}

	// The same text moved with new formatting is a Word move with a formatting change.
	const bold = await docx(
		p('First.', 'Second.', 'Third.') +
			'<w:p><w:r><w:rPr><w:b/></w:rPr><w:t>Relocated passage here.</w:t></w:r></w:p>' +
			p('Last.'),
	);
	const reformatted = await compareDocuments(original, bold, OPTIONS);
	const kinds = listRevisions(reformatted.model).map((entry) => entry.kind);
	expect(kinds).toEqual(expect.arrayContaining(['moveFrom', 'moveTo', 'formatChange']));
	expect(reformatted.notCompared).not.toContain('moves');
});
