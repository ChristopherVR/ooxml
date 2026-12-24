import { describe, expect, it } from 'vitest';
import JSZip from 'jszip';
import type { SnapshotMergeResult } from '../opc/merge-snapshots';
import { attr, auditPackage, EditedFile, named } from '../test-support/merge-files';
import type { MergeSide } from '../text/merge-overlap';
import { NS } from '../xml/namespaces';
import { mergeDocxSnapshots } from './merge-snapshots';
import { loadDocx } from './parse';

const W14 = 'http://schemas.microsoft.com/office/word/2010/wordml';
const TYPE = 'application/vnd.openxmlformats-officedocument.wordprocessingml';
type Note = 'footnote' | 'endnote';
interface Version {
	/** The text of the footnote and endnote after a paragraph, by its number. */
	footnotes?: Record<number, string>;
	endnotes?: Record<number, string>;
	/** What the saving program numbers its paragraphs and sessions with; none for one that does not. */
	session?: string;
	/** The ids of the separator, the continuation separator and the continuation notice. */
	separators?: readonly number[];
	/** More markup in the separator, such as a formatted line. */
	line?: string;
	/** Whether the file has separators although it has no note, as Word leaves them. */
	hasParts?: boolean;
	settings?: string;
}
const TYPES = ['separator', 'continuationSeparator', 'continuationNotice'];
let serial = 0;

/** A file with three paragraphs, as Word saves it with notes. */
async function docx({
	footnotes = {},
	endnotes = {},
	session,
	separators = [-1, 0],
	line = '',
	hasParts = false,
	settings = '',
}: Version = {}): Promise<Uint8Array> {
	const zip = new JSZip();
	// Word keeps the id of a paragraph with text, and gives those of the separators a new one.
	const marks = (text?: string) =>
		session
			? ` w14:paraId="${(text ? 0x20000000 + text.charCodeAt(0) * 256 + text.length : 0x10000000 + serial++).toString(16).toUpperCase()}" w14:textId="77777777" w:rsidR="${session}"`
			: '';
	const root = (name: string, content: string) =>
		`<w:${name} xmlns:w="${NS.w}" xmlns:w14="${W14}" xmlns:r="${NS.r}">${content}</w:${name}>`;
	const first = Math.max(0, ...separators) + 1;
	const texts: Record<Note, [number, string][]> = {
		footnote: Object.entries(footnotes).map(([at, text]) => [Number(at), text]),
		endnote: Object.entries(endnotes).map(([at, text]) => [Number(at), text]),
	};
	const isNoted = hasParts || texts.footnote.length + texts.endnote.length > 0;
	const kinds = isNoted ? (['footnote', 'endnote'] as const) : [];
	const parts = new Map<string, string>([
		[
			'document',
			root(
				'document',
				`<w:body>${[1, 2, 3]
					.map((number) => {
						const refs = (['footnote', 'endnote'] as const).flatMap((kind) =>
							texts[kind].flatMap(([at], index) =>
								at === number ? [`<w:r><w:${kind}Reference w:id="${first + index}"/></w:r>`] : [],
							),
						);
						return `<w:p w14:paraId="0000000${number}"><w:r><w:t>Paragraph ${number}</w:t></w:r>${refs.join('')}</w:p>`;
					})
					.join('')}<w:sectPr/></w:body>`,
			),
		],
		[
			'settings',
			root(
				'settings',
				`<w:zoom w:percent="100"/>${settings}${kinds.map((kind) => `<w:${kind}Pr>${separators.map((id) => `<w:${kind} w:id="${id}"/>`).join('')}</w:${kind}Pr>`).join('')}<w:compat/>`,
			),
		],
		[
			'styles',
			root(
				'styles',
				kinds
					.map(
						(kind) =>
							`<w:style w:type="paragraph" w:styleId="${kind}Text"><w:name w:val="${kind} text"/>${session ? `<w:rsid w:val="${session}"/>` : ''}<w:rPr><w:sz w:val="20"/></w:rPr></w:style>`,
					)
					.join(''),
			),
		],
	]);
	for (const kind of kinds)
		parts.set(
			`${kind}s`,
			root(
				`${kind}s`,
				separators
					.map(
						(id, at) =>
							`<w:${kind} w:type="${TYPES[at]}" w:id="${id}"><w:p${marks()}><w:pPr><w:spacing w:after="0"/>${at ? '' : line}</w:pPr>${at === 2 ? '' : `<w:r><w:${TYPES[at]}/></w:r>`}</w:p></w:${kind}>`,
					)
					.join('') +
					texts[kind]
						.map(
							([, text], index) =>
								`<w:${kind} w:id="${first + index}"><w:p${marks(text)}><w:r><w:t>${text}</w:t></w:r></w:p></w:${kind}>`,
						)
						.join(''),
			),
		);
	const names = [...parts.keys()];
	zip.file(
		'[Content_Types].xml',
		`<Types xmlns="${NS.contentTypes}"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>${names.map((name) => `<Override PartName="/word/${name}.xml" ContentType="${TYPE}.${name}${name === 'document' ? '.main' : ''}+xml"/>`).join('')}</Types>`,
	);
	const rels = (list: readonly (readonly [string, string])[]) =>
		`<Relationships xmlns="${NS.rels}">${list.map(([type, target], at) => `<Relationship Id="rId${at + 1}" Type="${NS.r}/${type}" Target="${target}"/>`).join('')}</Relationships>`;
	zip.file('_rels/.rels', rels([['officeDocument', 'word/document.xml']]));
	zip.file(
		'word/_rels/document.xml.rels',
		rels(names.slice(1).map((name) => [name, `${name}.xml`] as const)),
	);
	for (const [name, xml] of parts) zip.file(`word/${name}.xml`, xml);
	return zip.generateAsync({ type: 'uint8array' });
}

/** The separators of a file with what the settings name, and the note after each paragraph. */
async function notesOf(result: SnapshotMergeResult, kind: Note = 'footnote') {
	if (result.status !== 'merged') throw new Error(result.issues.join('\n'));
	expect(await auditPackage(result.bytes)).toEqual([]);
	const file = await EditedFile.open(result.bytes);
	const notes = named(file.doc(`word/${kind}s.xml`), kind);
	const ids = notes.map((note) => attr(note, 'id'));
	expect(new Set(ids).size).toBe(ids.length);
	// Every prefix is declared.
	const settingsXml = await file.zip.file('word/settings.xml')!.async('string');
	for (const [, prefix] of settingsXml.matchAll(/[\s<](\w+):\w+[\s=/>]/gu))
		expect(prefix === 'xmlns' || settingsXml.includes(`xmlns:${prefix}=`), prefix).toBe(true);
	const byId = new Map(notes.map((note) => [attr(note, 'id'), note]));
	const settings = named(file.doc('word/settings.xml'), `${kind}Pr`);
	expect(settings).toHaveLength(1);
	const { model } = await loadDocx(result.bytes);
	return {
		file,
		separators: notes.flatMap((note) => attr(note, 'type') ?? []),
		named: named(settings[0]!, kind).map((entry) => {
			const note = byId.get(attr(entry, 'id'));
			return note && attr(note, 'type');
		}),
		texts: named(file.doc('word/document.xml'), 'p').map((p) =>
			named(p, `${kind}Reference`)
				.map((node) => byId.get(attr(node, 'id'))!.textContent)
				.join(),
		),
		read: (kind === 'footnote' ? model.footnotes : model.endnotes)?.length ?? 0,
	};
}
const TWO = TYPES.slice(0, 2);
const bothWays = async (
	files: readonly [Uint8Array, Uint8Array, Uint8Array],
	check: (result: SnapshotMergeResult) => Promise<void>,
) => {
	const [base, mine, theirs] = files;
	await check(await mergeDocxSnapshots(base, mine, theirs));
	await check(await mergeDocxSnapshots(base, theirs, mine));
};

describe('the separators of footnotes and endnotes', () => {
	it.each([
		['by Word in both', { session: '00AA0001' }, { session: '00BB0002' }],
		['by a program without sessions in one', { session: '00AA0001' }, {}],
		['with other ids in one', { session: '00AA0001' }, { session: '00BB0002', separators: [0, 1] }],
		['with swapped ids in one', { session: '00AA0001' }, { separators: [0, -1] }],
	] as const)('are there once when both add the first note: %s', async (_name, one, other) => {
		for (const kind of ['footnote', 'endnote'] as const)
			await bothWays(
				[
					await docx(),
					await docx({ ...one, [`${kind}s`]: { 1: 'One' } }),
					await docx({ ...other, [`${kind}s`]: { 3: 'Two' } }),
				],
				async (result) => {
					for (const own of ['footnote', 'endnote'] as const) {
						const found = await notesOf(result, own);
						expect(found.separators).toEqual(TWO);
						expect([...found.named].sort()).toEqual([...TWO].sort());
						expect(found.texts).toEqual(own === kind ? ['One', '', 'Two'] : ['', '', '']);
						expect(found.read).toBe(own === kind ? 2 : 0);
					}
				},
			);
	});

	it('are there once when one adds the first footnote and the other the first endnote', async () => {
		await bothWays(
			[
				await docx(),
				await docx({ session: '00AA0001', footnotes: { 1: 'One' } }),
				await docx({ session: '00BB0002', endnotes: { 2: 'Two' } }),
			],
			async (result) => {
				const [footnotes, endnotes] = [await notesOf(result), await notesOf(result, 'endnote')];
				expect([footnotes.separators, endnotes.separators]).toEqual([TWO, TWO]);
				expect([footnotes.named, endnotes.named]).toEqual([TWO, TWO]);
				expect([footnotes.texts[0], endnotes.texts[1]]).toEqual(['One', 'Two']);
			},
		);
	});

	it('are those of the opened file although Word numbers their paragraphs whenever it saves', async () => {
		await bothWays(
			[
				await docx({ session: '00CC0003', hasParts: true }),
				await docx({ session: '00AA0001', footnotes: { 1: 'One' } }),
				await docx({ session: '00BB0002', footnotes: { 2: 'Two' } }),
			],
			async (result) => {
				const found = await notesOf(result);
				expect(found).toMatchObject({ separators: TWO, named: TWO, texts: ['One', 'Two', ''] });
			},
		);
	});

	it('include a notice that only one version has, whose id is a note in the other', async () => {
		await bothWays(
			[
				await docx(),
				await docx({ session: '00AA0001', footnotes: { 1: 'One' } }),
				await docx({ session: '00BB0002', separators: [-1, 0, 1], footnotes: { 2: 'Two' } }),
			],
			async (result) => {
				const found = await notesOf(result);
				expect([...found.separators].sort()).toEqual([...TYPES].sort());
				expect([...found.named].sort()).toEqual([...TYPES].sort());
				expect(found.texts).toEqual(['One', 'Two', '']);
			},
		);
	});

	it('are named by the settings that the other version changed', async () => {
		await bothWays(
			[
				await docx(),
				await docx({ session: '00AA0001', footnotes: { 1: 'One' } }),
				await docx({ settings: '<w:defaultTabStop w:val="800"/>' }),
			],
			async (result) => {
				const found = await notesOf(result);
				expect(found).toMatchObject({ separators: TWO, named: TWO, texts: ['One', '', ''] });
				expect(named(found.file.doc('word/settings.xml'), 'defaultTabStop')).toHaveLength(1);
			},
		);
	});

	it('are the changed ones, and a question when both changed them', async () => {
		const line = (value: string) => `<w:jc w:val="${value}"/>`;
		const one = await docx({ footnotes: { 1: 'One' }, line: line('center') });
		const other = await docx({ session: '00BB0002', footnotes: { 2: 'Two' } });
		const right = await docx({ footnotes: { 2: 'Two' }, line: line('right') });
		const base = await docx();
		const linesOf = async (result: SnapshotMergeResult) => {
			const { file, separators, named: refs } = await notesOf(result);
			expect([separators, refs]).toEqual([TWO, TWO]);
			return named(file.doc('word/footnotes.xml'), 'jc').map((node) => attr(node, 'val'));
		};
		await bothWays([base, one, other], async (result) => {
			expect(await linesOf(result)).toEqual(['center']);
		});
		const open = await mergeDocxSnapshots(base, one, right);
		const overlaps = open.status === 'unresolved' ? open.overlaps! : [];
		expect(new Set(overlaps.map(({ where }) => where))).toEqual(
			new Set(['Footnote -1', 'Endnote -1']),
		);
		for (const [side, value] of [
			['mine', 'center'],
			['theirs', 'right'],
		] as const) {
			const choices: Record<string, MergeSide> = {};
			for (const { id } of overlaps) choices[id] = side;
			expect(await linesOf(await mergeDocxSnapshots(base, one, right, { choices }))).toEqual([
				value,
			]);
		}
	});

	it('are one when both changed them and Word gave their paragraphs other ids', async () => {
		const path = 'word/footnotes.xml';
		const session = '00AA0001';
		const line = '<w:jc w:val="right"/>';
		const zip = await JSZip.loadAsync(await docx({ session, footnotes: { 1: 'One' } }));
		const plain = await zip.file(path)!.async('string');
		zip.file(path, plain.replace('<w:r><w:separator/></w:r>', ''));
		const none = await zip.generateAsync({ type: 'uint8array' });
		const base = await docx({ session: '00CC0003', hasParts: true });
		await bothWays([base, none, await docx({ session, line, hasParts: true })], async (result) => {
			if (result.status !== 'merged') return expect(result.overlaps?.length).toBeGreaterThan(0);
			const { file } = await notesOf(result);
			const [separator] = named(file.doc(path), 'footnote');
			expect(named(separator!, 'p')).toHaveLength(1);
			expect(named(separator!, 'jc')).toHaveLength(1);
			expect(named(separator!, 'separator')).toHaveLength(0);
		});
	});

	it('stay when one version removed its notes with their part', async () => {
		await bothWays(
			[
				await docx({ session: '00CC0003', footnotes: { 1: 'One' } }),
				await docx(),
				await docx({ session: '00CC0003', footnotes: { 1: 'One', 2: 'Two' } }),
			],
			async (result) => {
				const found = await notesOf(result);
				expect(found).toMatchObject({ separators: TWO, named: TWO, texts: ['', 'Two', ''] });
			},
		);
	});

	it('are named only while there is a part with them', async () => {
		await bothWays(
			[
				await docx({ session: '00CC0003', footnotes: { 1: 'One' } }),
				await docx(),
				await docx({
					session: '00CC0003',
					footnotes: { 1: 'One' },
					settings: '<w:defaultTabStop w:val="800"/>',
				}),
			],
			async (result) => {
				if (result.status !== 'merged') throw new Error(result.issues.join());
				const file = await EditedFile.open(result.bytes);
				for (const kind of ['footnote', 'endnote'] as const) {
					const refs = named(file.doc('word/settings.xml'), kind).map((node) => attr(node, 'id'));
					const part = file.zip.file(`word/${kind}s.xml`)
						? named(file.doc(`word/${kind}s.xml`), kind).map((node) => attr(node, 'id'))
						: [];
					expect(part).toEqual(expect.arrayContaining(refs));
				}
			},
		);
	});

	it('are named in settings that declare the main namespace as the default one', async () => {
		const zip = await JSZip.loadAsync(await docx());
		zip.file('word/settings.xml', `<settings xmlns="${NS.w}"><compat/></settings>`);
		const base = await zip.generateAsync({ type: 'uint8array' });
		zip.file(
			'word/settings.xml',
			`<settings xmlns="${NS.w}"><trackRevisions/><compat/></settings>`,
		);
		const theirs = await zip.generateAsync({ type: 'uint8array' });
		await bothWays([base, await docx({ footnotes: { 1: 'One' } }), theirs], async (result) => {
			if (result.status !== 'merged') return expect(result.overlaps?.length).toBeGreaterThan(0);
			expect(await notesOf(result)).toMatchObject({ separators: TWO, named: TWO });
		});
		const noted = await JSZip.loadAsync(await docx({ footnotes: { 1: 'One' } }));
		noted.file('word/settings.xml', `<settings xmlns="${NS.w}"><compat/></settings>`);
		const bare = await noted.generateAsync({ type: 'uint8array' });
		await bothWays([base, bare, await docx({ footnotes: { 2: 'Two' } })], async (result) => {
			if (result.status !== 'merged') return expect(result.overlaps?.length).toBeGreaterThan(0);
			expect(await notesOf(result)).toMatchObject({ separators: TWO, named: TWO });
		});
	});

	it.each([
		['its space', (xml: string) => xml.replace('w:after="0"', 'w:after="400"'), 'w:after="400"'],
		['no line', (xml: string) => xml.replace('<w:r><w:separator/></w:r>', ''), undefined],
		['another line', (xml: string) => xml.replace(/<w:p><w:pPr>/u, '<w:p/>$&'), '<w:p/>'],
	] as const)('are as one version changed them: %s', async (_name, change, mark) => {
		const path = 'word/footnotes.xml';
		const zip = await JSZip.loadAsync(await docx({ footnotes: { 1: 'One' } }));
		const plain = await zip.file(path)!.async('string');
		zip.file(path, change(plain));
		expect(await zip.file(path)!.async('string')).not.toBe(plain);
		const mine = await zip.generateAsync({ type: 'uint8array' });
		const theirs = await docx({ session: '00BB0002', footnotes: { 2: 'Two' } });
		await bothWays([await docx(), mine, theirs], async (result) => {
			const { file, separators } = await notesOf(result);
			expect(separators).toEqual(TWO);
			const xml = await file.zip.file(path)!.async('string');
			if (mark) expect(xml).toContain(mark);
			else expect(xml).not.toContain('<w:separator/>');
		});
	});
});

describe('notes that say the same', () => {
	/** The notes after each paragraph, or that the merge asks. */
	const both = async (base: Version, one: Version, other: Version, kind: Note) => {
		const found: (string[] | 'asks')[] = [];
		await bothWays([await docx(base), await docx(one), await docx(other)], async (result) => {
			found.push(result.status === 'merged' ? (await notesOf(result, kind)).texts : 'asks');
			if (result.status !== 'merged') expect(result.overlaps?.length).toBeGreaterThan(0);
		});
		expect(found[0]).toEqual(found[1]);
		return found[0];
	};
	const kinds = ['footnote', 'endnote'] as const;

	it.each(kinds)(
		'keep an edit of one when the other goes and the %ss are renumbered',
		async (kind) => {
			const notes = (texts: Record<number, string>) => ({ [`${kind}s`]: texts });
			// In both versions the second is gone.
			expect(
				await both(
					notes({ 1: 'Ibid.', 3: 'Ibid.' }),
					notes({ 1: 'Edited' }),
					{ separators: [0, 1], ...notes({ 1: 'Ibid.' }) },
					kind,
				),
			).toEqual(['Edited', '', '']);
			// The first is gone, and the second has its number now.
			expect(
				await both(
					notes({ 1: 'Ibid.', 3: 'Ibid.' }),
					notes({ 1: 'Ibid.', 3: 'Edited' }),
					notes({ 3: 'Ibid.' }),
					kind,
				),
			).toEqual(['', '', 'Edited']);
			// Each deleted what the other changed.
			expect(
				await both(
					notes({ 1: 'Ibid.', 2: 'Ibid.', 3: 'Ibid.' }),
					notes({ 1: 'Edited', 3: 'Ibid.' }),
					notes({ 2: 'Ibid.', 3: 'Ibid.' }),
					kind,
				),
			).toBe('asks');
		},
	);

	it.each(kinds)('are two when both add an %s with one text and one number', async (kind) => {
		const notes = (texts: Record<number, string>) => ({ [`${kind}s`]: texts });
		expect(
			await both(
				notes({ 2: 'Ibid.' }),
				notes({ 1: 'Ibid.', 2: 'Ibid.' }),
				notes({ 2: 'Ibid.', 3: 'Ibid.' }),
				kind,
			),
		).toEqual(['Ibid.', 'Ibid.', 'Ibid.']);
	});
});
