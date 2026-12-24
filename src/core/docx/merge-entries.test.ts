import { describe, expect, it } from 'vitest';
import {
	attr,
	auditPackage,
	editFile,
	EditedFile,
	insertAfter,
	named,
	remove,
	repositoryFile,
	setAttr,
	texts,
} from '../test-support/merge-files';
import type { SnapshotMergeResult } from '../opc/merge-snapshots';
import { NS } from '../xml/namespaces';
import { mergeDocxSnapshots } from './merge-snapshots';

const DOC = 'word/document.xml';
const base = repositoryFile('samples/docx/technical-report.docx');
const paragraph = (file: EditedFile, start: string) =>
	named(file.doc(DOC), 'p').find((p) => p.textContent!.startsWith(start))!;
const merged = async (result: SnapshotMergeResult) => {
	if (result.status !== 'merged') throw new Error(result.issues.join('\n'));
	expect(await auditPackage(result.bytes)).toEqual([]);
	return EditedFile.open(result.bytes);
};

/** Adds a note or comment with the next free id, as each program does by itself. */
function addEntry(file: EditedFile, kind: 'footnote' | 'comment', start: string, text: string) {
	const part = `word/${kind}s.xml`;
	const entries = named(file.doc(part), kind);
	const id = String(Math.max(...entries.map((node) => Number(attr(node, 'id')))) + 1);
	const own = entries.at(-1)!.cloneNode(true) as Element;
	setAttr(own, 'id', id);
	for (const p of named(own, 'p'))
		for (const old of Array.from(p.attributes))
			if (old.localName === 'paraId') p.removeAttributeNode(old);
	texts(own).forEach((node, at) => (node.textContent = at ? '' : text));
	insertAfter(entries.at(-1)!, own);
	const run = named(file.doc(DOC), `${kind}Reference`)[0]!.parentNode!.cloneNode(true) as Element;
	const [reference, ...others] = named(run, `${kind}Reference`);
	setAttr(reference!, 'id', id);
	for (const other of others) remove(other);
	paragraph(file, start).appendChild(run);
}
/** The text of the entry that a paragraph refers to. */
function entryOf(file: EditedFile, kind: 'footnote' | 'comment', start: string) {
	const reference = named(paragraph(file, start), `${kind}Reference`).at(-1)!;
	const id = attr(reference, 'id');
	const entry = named(file.doc(`word/${kind}s.xml`), kind).find((node) => attr(node, 'id') === id)!;
	return entry.textContent!.trim();
}

describe('what the text of a Word file names by an id', () => {
	it.each(['footnote', 'comment'] as const)(
		'keeps the new %s of each version, although both have one id',
		async (kind) => {
			const result = await merged(
				await mergeDocxSnapshots(
					base,
					await editFile(base, (file) => addEntry(file, kind, 'The Greywharf tidal', 'My entry')),
					await editFile(base, (file) => addEntry(file, kind, 'Six environmental', 'Their entry')),
				),
			);
			expect(entryOf(result, kind, 'The Greywharf tidal')).toBe('My entry');
			expect(entryOf(result, kind, 'Six environmental')).toBe('Their entry');
		},
	);

	it('keeps both changes when each version numbered headers and relationships anew', async () => {
		const mine = await editFile(base, (file) => {
			texts(file.doc('word/header2.xml'))[0]!.textContent = 'My header';
			file.rename(/^word\/header\d+\.xml$/u, ['word/header2.xml', 'word/header3.xml']);
			file.renumber(DOC, 40);
		});
		const theirs = await editFile(base, (file) => {
			texts(file.doc('word/footer1.xml'))[0]!.textContent = 'Their footer';
			file.rename(/^word\/footer\d+\.xml$/u, ['word/footer4.xml', 'word/footer1.xml']);
			file.renumber(DOC, 7);
		});
		const file = await merged(await mergeDocxSnapshots(base, mine, theirs));
		const uses = (kind: string, from: EditedFile) => {
			const parts = new Map(file === from ? file.links(DOC, kind).map((l) => [l.id, l.path]) : []);
			return named(from.doc(DOC), `${kind}Reference`).map(
				(node) =>
					from.doc(parts.get(node.getAttributeNS(node.lookupNamespaceURI('r'), 'id')!)!)
						.documentElement.textContent!,
			);
		};
		expect(uses('header', file).filter((text) => text.startsWith('My header'))).toHaveLength(1);
		expect(uses('footer', file).filter((text) => text.startsWith('Their footer'))).not.toEqual([]);
	});

	it('removes a note with its reference, also one that the other version never touched', async () => {
		const mine = await editFile(base, (file) => {
			const reference = named(file.doc(DOC), 'footnoteReference')[1]!;
			const id = attr(reference, 'id');
			remove(reference.parentNode as Element);
			for (const node of named(file.doc('word/footnotes.xml'), 'footnote'))
				if (attr(node, 'id') === id) remove(node);
		});
		const theirs = await editFile(base, (file) =>
			addEntry(file, 'footnote', 'Six environmental', 'New'),
		);
		const file = await merged(await mergeDocxSnapshots(base, mine, theirs));
		const used = named(file.doc(DOC), 'footnoteReference').map((node) => attr(node, 'id'));
		const notes = named(file.doc('word/footnotes.xml'), 'footnote')
			.filter((node) => !attr(node, 'type'))
			.map((node) => attr(node, 'id'));
		expect(notes.sort()).toEqual(used.sort());
		expect(used).toHaveLength(5);
	});

	it('merges files that already had a reference to a missing note', async () => {
		const faulty = await editFile(base, (file) => {
			setAttr(named(file.doc(DOC), 'footnoteReference')[0]!, 'id', '987');
		});
		const edit = (start: string, text: string) =>
			editFile(faulty, (file) => {
				texts(paragraph(file, start)).at(-1)!.textContent += text;
			});
		const result = await mergeDocxSnapshots(
			faulty,
			await edit('The Greywharf tidal', ' My end.'),
			await edit('Six environmental', ' Their end.'),
		);
		if (result.status !== 'merged') throw new Error(result.issues.join('\n'));
		const file = await EditedFile.open(result.bytes);
		expect(paragraph(file, 'The Greywharf tidal').textContent).toContain('My end.');
		expect(paragraph(file, 'Six environmental').textContent).toContain('Their end.');
		expect(attr(named(file.doc(DOC), 'footnoteReference')[0]!, 'id')).toBe('987');
	});

	it('keeps a note that one version removed and the other refers to once more', async () => {
		const second = (file: EditedFile) => named(file.doc(DOC), 'footnoteReference')[1]!;
		const mine = await editFile(base, (file) => {
			const id = attr(second(file), 'id');
			remove(second(file).parentNode as Element);
			for (const node of named(file.doc('word/footnotes.xml'), 'footnote'))
				if (attr(node, 'id') === id) remove(node);
		});
		const theirs = await editFile(base, (file) => {
			paragraph(file, 'Six environmental').appendChild(second(file).parentNode!.cloneNode(true));
		});
		const result = await mergeDocxSnapshots(base, mine, theirs);
		const file = await merged(result);
		expect(entryOf(file, 'footnote', 'Six environmental')).not.toBe('');
	});

	it.each(['mine', 'theirs'] as const)(
		'asks about a style that both versions added with other formatting: %s',
		async (side) => {
			const add = (start: string, size: string) =>
				editFile(base, (file) => {
					const last = named(file.doc('word/styles.xml'), 'style').at(-1)!;
					const own = last.cloneNode(false) as Element;
					setAttr(own, 'styleId', 'New');
					setAttr(own, 'type', 'character');
					const element = (parent: Element, name: string, value?: string) => {
						const node = parent.ownerDocument.createElementNS(NS.w, `w:${name}`);
						if (value) node.setAttributeNS(NS.w, 'w:val', value);
						return parent.appendChild(node);
					};
					element(own, 'name', 'New');
					element(element(own, 'rPr'), 'sz', size);
					insertAfter(last, own);
					const run = named(paragraph(file, start), 'r')[0]!;
					for (const old of named(run, 'rPr')) remove(old);
					const properties = element(run, 'rPr');
					element(properties, 'rStyle', 'New');
					run.insertBefore(properties, run.firstChild);
				});
			const files = [
				base,
				await add('The Greywharf tidal', '40'),
				await add('Six environmental', '50'),
			] as const;
			const open = await mergeDocxSnapshots(...files);
			const overlaps = open.status === 'unresolved' ? open.overlaps! : [];
			expect(overlaps.map(({ where }) => where)).toEqual(['Style New']);
			const choices = { [overlaps[0]!.id]: side };
			const file = await merged(await mergeDocxSnapshots(...files, { choices }));
			const own = named(file.doc('word/styles.xml'), 'style').filter(
				(node) => attr(node, 'styleId') === 'New',
			);
			expect(own.map((node) => attr(named(node, 'sz')[0]!, 'val'))).toEqual([
				side === 'mine' ? '40' : '50',
			]);
			expect(named(file.doc(DOC), 'rStyle').filter((n) => attr(n, 'val') === 'New')).toHaveLength(
				2,
			);
		},
	);
});
