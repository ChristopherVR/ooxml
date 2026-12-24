import { describe, expect, it } from 'vitest';
import type { SnapshotMergeResult } from '../../opc/merge-snapshots';
import {
	auditPackage,
	editFile,
	EditedFile,
	insertAfter,
	named,
	remove,
	repositoryFile,
	texts,
} from '../../test-support/merge-files';
import type { MergeSide } from '../../text/merge-overlap';
import { NS } from '../../xml/namespaces';
import { buildXml } from '../../xml/xml';
import { mergePptxSnapshots } from '../merge-snapshots';

const SHOW = 'ppt/presentation.xml';
const deck = repositoryFile('samples/pptx/data-story-ridership.pptx');
type Files = readonly [Uint8Array, Uint8Array, Uint8Array];

const entries = (file: EditedFile) =>
	named(file.doc(SHOW), 'sldId').filter((node) => node.parentNode!.nodeName === 'p:sldIdLst');
const pathOf = (file: EditedFile, entry: Element) =>
	file.links(SHOW, 'slide').find(({ id }) => id === entry.getAttributeNS(NS.r, 'id'))!.path;
const removeSlide = (file: EditedFile, at: number) => {
	const entry = entries(file)[at]!;
	const [id, link] = [entry.getAttribute('id'), entry.getAttributeNS(NS.r, 'id')];
	for (const node of named(file.doc(SHOW), 'sldId'))
		if (node.getAttribute('id') === id) remove(node);
	for (const node of named(file.doc(SHOW), 'sld'))
		if (node.getAttributeNS(NS.r, 'id') === link) remove(node);
	for (const own of file.links(SHOW, 'slide')) if (own.id === link) remove(own.node);
	file.prune();
	file.rename(
		/^ppt\/slides\/slide\d+\.xml$/u,
		entries(file).map((own) => pathOf(file, own)),
	);
};
const merged = async (result: SnapshotMergeResult) => {
	if (result.status !== 'merged') throw new Error(result.issues.join('\n'));
	expect(await auditPackage(result.bytes)).toEqual([]);
	return EditedFile.open(result.bytes);
};
const settle = async (files: Files, side: MergeSide) => {
	const choices: Record<string, MergeSide> = {};
	let result = await mergePptxSnapshots(...files);
	for (let round = 0; round < 4 && result.status === 'unresolved'; round++) {
		for (const { id } of result.overlaps!) choices[id] = side;
		result = await mergePptxSnapshots(...files, { choices });
	}
	return merged(result);
};

/** Adds a copy of the text of the second slide after it, with the id 9000. */
function addSlide(file: EditedFile): void {
	const [entry, from] = [entries(file)[1]!, pathOf(file, entries(file)[1]!)];
	const slide = file.doc(from).cloneNode(true) as Document;
	for (const node of ['pic', 'graphicFrame', 'extLst'].flatMap((name) => named(slide, name)))
		remove(node);
	file.set('ppt/slides/slide99.xml', buildXml(slide));
	file.set('ppt/slides/_rels/slide99.xml.rels', `<Relationships xmlns="${NS.rels}"/>`);
	const layout = file.links(from, 'slideLayout')[0]!.path;
	file.addLink('ppt/slides/slide99.xml', 'rId1', `${NS.r}/slideLayout`, `/${layout}`);
	file.addType(
		'ppt/slides/slide99.xml',
		'application/vnd.openxmlformats-officedocument.presentationml.slide+xml',
	);
	file.addLink(SHOW, 'rId900', `${NS.r}/slide`, 'slides/slide99.xml');
	const own = insertAfter(entry, entry.cloneNode(true) as Element);
	own.setAttribute('id', '9000');
	own.setAttributeNS(NS.r, 'r:id', 'rId900');
}

describe('merging whole presentations', () => {
	it('keeps the right slides when removing one gave the others new part names', async () => {
		const title = (file: EditedFile, at: number) =>
			texts(file.doc(pathOf(file, entries(file)[at]!)))[0]!;
		const mine = await editFile(deck, (file) => removeSlide(file, 1));
		const theirs = await editFile(deck, (file) => {
			title(file, 4).textContent = 'Their title';
		});
		const file = await merged(await mergePptxSnapshots(deck, mine, theirs));
		expect(entries(file)).toHaveLength(12);
		expect(title(file, 3).textContent).toBe('Their title');
	});

	it.each(['mine', 'theirs'] as const)(
		'has every slide once when one version moved a slide past a new one: %s',
		async (side) => {
			const mine = await editFile(deck, (file) => addSlide(file));
			const theirs = await editFile(deck, (file) => {
				insertAfter(entries(file)[2]!, entries(file)[1]!);
			});
			const ids = (file: EditedFile) => entries(file).map((node) => node.getAttribute('id'));
			const result = await settle([deck, mine, theirs], side);
			expect(ids(result)).toEqual(ids(await EditedFile.open(side === 'mine' ? mine : theirs)));
		},
	);

	it('gives a new slide an id that PowerPoint accepts when the last one is taken', async () => {
		const base = await editFile(deck, (file) => {
			for (const node of named(file.doc(SHOW), 'sldId'))
				if (node.getAttribute('id') === '256') node.setAttribute('id', '2147483647');
		});
		const add = (text: string) =>
			editFile(base, (file) => {
				addSlide(file);
				texts(file.doc('ppt/slides/slide99.xml'))[0]!.textContent = text;
			});
		const result = await settle([base, await add('mine'), await add('theirs')], 'mine');
		const ids = entries(result).map((node) => Number(node.getAttribute('id')));
		expect(ids).toHaveLength(entries(await EditedFile.open(base)).length + 2);
		expect(new Set(ids).size).toBe(ids.length);
		expect(Math.max(...ids)).toBe(2147483647);
	});

	it('takes a removed slide out of a custom show the other version made', async () => {
		const mine = await editFile(deck, (file) => removeSlide(file, 1));
		const theirs = await editFile(deck, (file) => {
			const doc = file.doc(SHOW);
			const list = doc.createElementNS(NS.p, 'p:custShowLst');
			const show = list.appendChild(doc.createElementNS(NS.p, 'p:custShow'));
			show.setAttribute('name', 'Short');
			show.setAttribute('id', '0');
			const slides = show.appendChild(doc.createElementNS(NS.p, 'p:sldLst'));
			for (const at of [1, 2]) {
				const slide = slides.appendChild(doc.createElementNS(NS.p, 'p:sld'));
				slide.setAttributeNS(NS.r, 'r:id', entries(file)[at]!.getAttributeNS(NS.r, 'id')!);
			}
			const size = named(doc, 'notesSz')[0]!;
			size.parentNode!.insertBefore(list, size.nextSibling);
		});
		const files = [deck, mine, theirs] as const;
		const file = await settle(files, 'mine');
		expect(entries(file)).toHaveLength(12);
		const [only, ...rest] = named(file.doc(SHOW), 'sld');
		expect(rest).toEqual([]);
		expect(only!.getAttributeNS(NS.r, 'id')).toBe(entries(file)[1]!.getAttributeNS(NS.r, 'id'));
	});

	it('names a changed theme with the master that uses it', async () => {
		const color = (value: string) =>
			editFile(deck, (file) => {
				named(file.doc('ppt/theme/theme1.xml'), 'srgbClr')[2]!.setAttribute('val', value);
			});
		const files = [deck, await color('112233'), await color('445566')] as const;
		const result = await mergePptxSnapshots(...files);
		expect(result.status === 'unresolved' && result.overlaps).toMatchObject([
			{ where: 'Master 1, settings theme', kind: 'edited' },
		]);
		const file = await settle(files, 'theirs');
		expect(named(file.doc('ppt/theme/theme1.xml'), 'srgbClr')[2]!.getAttribute('val')).toBe(
			'445566',
		);
	});

	it('leaves every part that nobody changed exactly as it was saved', async () => {
		const edit = (slide: number) =>
			editFile(deck, (file) => {
				texts(file.doc(`ppt/slides/slide${slide}.xml`))[0]!.textContent = `Slide ${slide}`;
			});
		const [mine, theirs] = [await edit(2), await edit(3)];
		const file = await merged(await mergePptxSnapshots(deck, mine, theirs));
		const saved = await EditedFile.open(theirs);
		expect(file.names.sort()).toEqual(saved.names.sort());
		for (const name of file.names)
			if (name !== 'ppt/slides/slide2.xml')
				expect(await file.zip.file(name)!.async('uint8array'), name).toEqual(
					await saved.zip.file(name)!.async('uint8array'),
				);
	});

	it('asks about the title alone, also when the subject has the same words', async () => {
		const launch = repositoryFile('samples/pptx/product-launch-keynote.pptx');
		const name = (title: string, author?: string) =>
			editFile(launch, (file) => {
				const core = file.doc('docProps/core.xml');
				named(core, 'title')[0]!.textContent = title;
				if (author) named(core, 'creator')[0]!.textContent = author;
			});
		const files = [launch, await name('My title'), await name('Their title', 'Someone')] as const;
		const result = await mergePptxSnapshots(...files);
		expect(result).toMatchObject({
			status: 'unresolved',
			issues: [expect.stringMatching(/\|title.+overlapping text changes/u)],
			overlaps: [{ where: 'Settings title' }],
		});
		const core = (await settle(files, 'mine')).doc('docProps/core.xml');
		expect(named(core, 'title')[0]!.textContent).toBe('My title');
		expect(named(core, 'creator')[0]!.textContent).toBe('Someone');
	});
});
