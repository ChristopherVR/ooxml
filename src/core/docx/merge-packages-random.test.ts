import { describe, expect, it } from 'vitest';
import type { MergeSide } from '../text/merge-overlap';
import {
	attr,
	auditPackage,
	countMarks,
	editFile,
	insertAfter,
	named,
	remove,
	repositoryFile,
	seededRandom,
	setAttr,
	texts,
	wrongMarks,
	type EditedFile,
} from '../test-support/merge-files';
import { mergeDocxSnapshots } from './merge-snapshots';

const MAIN = 'word/document.xml';
const NOTE = 'word/footnotes.xml';
type Random = (below: number) => number;

const pickOne = <T>(list: readonly T[], random: Random): T | undefined =>
	list.length ? list[random(list.length)] : undefined;
const isEmptyOfRanges = (p: Element) =>
	![
		'bookmarkStart',
		'bookmarkEnd',
		'commentRangeStart',
		'commentRangeEnd',
		'fldChar',
		'sectPr',
	].some((name) => named(p, name).length);
/** The few paragraphs both authors work on: text only, and in the body itself. */
const plain = (file: EditedFile) =>
	named(file.doc(MAIN), 'p')
		.filter(
			(p) =>
				p.parentNode!.nodeName === 'w:body' &&
				texts(p).length &&
				isEmptyOfRanges(p) &&
				!named(p, 'drawing').length &&
				!named(p, 'pict').length,
		)
		.slice(0, 7);
let serial = 0;
const word = (name: string) => `Zq${name}${(serial++).toString(36)}`;
const withoutId = (p: Element) => {
	for (const own of Array.from(p.attributes))
		if (/^(?:paraId|textId)$/u.test(own.localName)) p.removeAttributeNode(own);
	return p;
};

/** What an author does to a report; each writes words that are nowhere else. */
const EDITS: readonly ((file: EditedFile, name: string, random: Random) => void)[] = [
	function rewrite(file, name, random) {
		const text = pickOne(
			plain(file).flatMap((p) => texts(p)),
			random,
		);
		if (text) text.textContent = `${text.textContent} ${word(name)}`;
	},
	function removeParagraph(file, _name, random) {
		const p = pickOne(plain(file), random);
		if (p) remove(p);
	},
	function add(file, name, random) {
		const p = pickOne(plain(file), random);
		if (!p) return;
		const copy = withoutId(p.cloneNode(true) as Element);
		const [first, ...rest] = texts(copy);
		first!.textContent = `${word(name)} ${word(name)}`;
		for (const text of rest) text.textContent = '';
		insertAfter(p, copy);
	},
	function split(file, _name, random) {
		const p = pickOne(
			plain(file).filter((own) => named(own, 'r').length > 1),
			random,
		);
		if (!p) return;
		const runs = named(p, 'r').filter((run) => run.parentNode === p);
		if (runs.length < 2) return;
		const next = withoutId(p.cloneNode(false) as Element);
		for (const run of runs.slice(1)) next.appendChild(run);
		insertAfter(p, next);
	},
	function join(file, _name, random) {
		const p = pickOne(plain(file), random);
		const next = p?.nextSibling as Element | null | undefined;
		if (!p || !next || !plain(file).includes(next)) return;
		for (const run of named(next, 'r').filter((own) => own.parentNode === next)) p.appendChild(run);
		remove(next);
	},
	function move(file, _name, random) {
		const [p, to] = [pickOne(plain(file), random), pickOne(plain(file), random)];
		if (p && to && p !== to) insertAfter(to, p);
	},
	function note(file, name, random) {
		const p = pickOne(plain(file), random);
		if (!p) return;
		const reference = named(file.doc(MAIN), 'footnoteReference')[0];
		if (!reference) return;
		const list = named(file.doc(NOTE), 'footnote');
		const id = String(Math.max(...list.map((node) => Number(attr(node, 'id')))) + 1);
		const own = list.at(-1)!.cloneNode(true) as Element;
		setAttr(own, 'id', id);
		for (const paragraph of named(own, 'p')) withoutId(paragraph);
		texts(own).forEach((text, at) => (text.textContent = at ? '' : word(name)));
		insertAfter(list.at(-1)!, own);
		const run = reference.parentNode!.cloneNode(true) as Element;
		setAttr(named(run, 'footnoteReference')[0]!, 'id', id);
		p.appendChild(run);
	},
	function removeNote(file, _name, random) {
		const reference = pickOne(named(file.doc(MAIN), 'footnoteReference'), random);
		if (!reference) return;
		const id = attr(reference, 'id');
		remove(reference.parentNode as Element);
		for (const node of named(file.doc(NOTE), 'footnote')) if (attr(node, 'id') === id) remove(node);
	},
	function editNote(file, name, random) {
		const text = pickOne(texts(file.doc(NOTE)), random);
		if (text) text.textContent = `${text.textContent} ${word(name)}`;
	},
	function chart(file, _name, random) {
		const path = pickOne(['word/charts/chart1.xml', 'word/charts/chart2.xml'], random)!;
		if (!file.names.includes(path)) return;
		const value = pickOne(named(file.doc(path), 'v'), random)!;
		value.textContent = String(random(1000));
	},
	function removeObject(file, _name, random) {
		const drawing = pickOne(named(file.doc(MAIN), 'drawing'), random);
		if (drawing) remove(drawing);
	},
	function style(file, _name, random) {
		const size = pickOne(named(file.doc('word/styles.xml'), 'sz'), random)!;
		setAttr(size, 'val', String(16 + random(40)));
	},
	function header(file, name, random) {
		const path = pickOne(
			file.names.filter((own) => /word\/(?:header|footer)\d\.xml$/u.test(own)),
			random,
		)!;
		const text = pickOne(texts(file.doc(path)), random);
		if (text) text.textContent = `${text.textContent} ${word(name)}`;
	},
	function row(file, _name, random) {
		const own = pickOne(named(file.doc(MAIN), 'tr'), random);
		if (own && named(own.parentNode as Element, 'tr').length > 2) remove(own);
	},
	function picture(file, _name, random) {
		file.set('word/media/site-plan.png', new Uint8Array([137, 80, random(3)]));
	},
	function comment(file, name, random) {
		const text = pickOne(texts(file.doc('word/comments.xml')), random);
		if (text) text.textContent = `${text.textContent} ${word(name)}`;
	},
	function resave(file, _name, random) {
		file.renumber(MAIN, 1 + random(90));
	},
];

describe('merging random edits of a real report', () => {
	const report = repositoryFile('samples/docx/technical-report.docx');
	/** Every paragraph has a word of its own, so that a lost or a doubled one is noticed. */
	const marked = editFile(report, (file) => {
		for (const path of [MAIN, NOTE, 'word/comments.xml'])
			for (const p of named(file.doc(path), 'p')) {
				const text = texts(p).at(-1);
				if (text) text.textContent = `${text.textContent} ${word('B')}`;
			}
	});
	it.each(Array.from({ length: Number(process.env.MERGE_SEEDS ?? 6) }, (_, at) => at + 1))(
		'keeps every edit or asks, whatever is chosen: %i',
		async (seed) => {
			const base = await marked;
			const random = seededRandom(seed * 7919);
			const log: string[] = [];
			const edit = (name: string) =>
				editFile(base, (file) => {
					for (let count = 1 + random(6); count; count--) {
						const own = pickOne(EDITS, random)!;
						log.push(`${name} ${own.name}`);
						own(file, name, random);
					}
					// Word names headers, charts and pictures anew when it saves.
					if (random(2))
						for (const kind of ['header', 'footer', 'charts/chart'])
							file.rename(
								new RegExp(`^word/${kind}\\d+\\.`, 'u'),
								[...file.names].sort(() => random(3) - 1),
							);
					// Word saves no note that nothing refers to.
					const used = new Set(
						named(file.doc(MAIN), 'footnoteReference').map((node) => attr(node, 'id')),
					);
					for (const node of named(file.doc(NOTE), 'footnote'))
						if (!attr(node, 'type') && !used.has(attr(node, 'id'))) remove(node);
				});
			const files = [base, await edit('M'), await edit('T')] as const;
			const known = new Set((await Promise.all(files.map(auditPackage))).flat());
			const marks = await Promise.all(files.map(countMarks));
			for (const plan of ['mine', 'theirs', 'mixed'] as const) {
				const choices: Record<string, MergeSide> = {};
				let asked = 0;
				let result = await mergeDocxSnapshots(...files, { choices });
				for (let round = 0; round < 6 && result.status === 'unresolved'; round++) {
					expect(result.overlaps, `${log.join()}\n${result.issues.join('\n')}`).toBeDefined();
					for (const { id, where } of result.overlaps!) {
						// Something smaller than the file can always be chosen here.
						expect(where).not.toBe('Whole document');
						choices[id] ??= plan === 'mixed' ? (random(2) ? 'mine' : 'theirs') : plan;
						asked++;
					}
					result = await mergeDocxSnapshots(...files, { choices });
				}
				if (result.status !== 'merged') throw new Error(`${log.join()}: ${result.issues.join()}`);
				const faults = (await auditPackage(result.bytes)).filter((fault) => !known.has(fault));
				expect(faults, `${plan} of ${log.join()}`).toEqual([]);
				const found = await countMarks(result.bytes);
				expect(
					wrongMarks(marks, found, plan === 'mixed' ? undefined : plan, asked > 0),
					`${plan} of ${log.join()}`,
				).toEqual([]);
			}
		},
		60_000,
	);
});
