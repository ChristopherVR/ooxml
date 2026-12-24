// Programs number the parts of a drawing and their relationships anew when they save. That is no
// edit; what the drawing shows, and where a link leads, is.
import JSZip from 'jszip';
import { describe, expect, it } from 'vitest';
import { mapStrictPackageParts } from '../../opc/strict-markup';
import {
	attr,
	auditPackage,
	editFile,
	type EditedFile,
	everyElement,
	named,
	remove,
	setAttr,
} from '../../test-support/merge-files';
import { relationshipsPartFor } from '../../opc/relationships';
import { NS } from '../../xml/namespaces';
import { createEditSession } from '../edit/session';
import { loadXlsx } from '../read/load';
import { saveXlsx } from '../write/save';
import { differences, fixtureFile, type Session } from './merge-cases-fixtures';
import { mergeWorkbookSnapshots } from './merge-snapshots';

const DRAWING = 'xl/drawings/drawing1.xml';
const LINK = `${NS.r}/hyperlink`;
type Change = (file: EditedFile) => void;

const typed = async (bytes: Uint8Array, row: number, edit?: (own: Session) => unknown) => {
	const book = await loadXlsx(bytes);
	const session = createEditSession(book);
	session.setCellInput(0, row, 40, `Row ${row}`);
	edit?.(session);
	return saveXlsx(book);
};
/** Written by the same XML writer as the versions that `editFile` makes. */
const written = (bytes: Uint8Array, change: Change = () => {}) => editFile(bytes, change);

/** Gives the ids of a part to other relationships of it, and lists those the other way round. */
const shuffled =
	(owner: string): Change =>
	(file) => {
		const root = file.doc(relationshipsPartFor(owner)).documentElement;
		const rels = named(root, 'Relationship');
		const ids = rels.map((node) => attr(node, 'Id')!);
		const next = new Map(ids.map((id, at) => [id, ids[(at + 1) % ids.length]!]));
		for (const node of rels.reverse()) {
			setAttr(node, 'Id', next.get(attr(node, 'Id')!)!);
			root.appendChild(node);
		}
		for (const node of everyElement(file.doc(owner)))
			for (const own of Array.from(node.attributes))
				if (own.namespaceURI === NS.r) own.value = next.get(own.value) ?? own.value;
		for (const name of file.names.filter((path) => /diagrams\/data\d*\.xml$/u.test(path)))
			for (const node of named(file.doc(name), 'dataModelExt'))
				setAttr(node, 'relId', next.get(attr(node, 'relId')!)!);
	};
const all =
	(...changes: Change[]): Change =>
	(file) =>
		changes.forEach((change) => change(file));

/** Lets the objects of the drawing lead to `targets`, each through a relationship of its own. */
const linked =
	(targets: readonly string[]): Change =>
	(file) => {
		const objects = named(file.doc(DRAWING), 'cNvPr');
		targets.forEach((target, at) => {
			const id = `link${at}`;
			file.addLink(DRAWING, id, LINK, target);
			const rel = named(file.doc(relationshipsPartFor(DRAWING)), 'Relationship').at(-1)!;
			if (!target.startsWith('#')) rel.setAttribute('TargetMode', 'External');
			const node = objects[at]!.ownerDocument.createElementNS(NS.a, 'a:hlinkClick');
			node.setAttributeNS(NS.r, 'r:id', id);
			objects[at]!.insertBefore(node, objects[at]!.firstChild);
		});
	};
/** Where the links of the drawing of a file lead, in the order of its objects. */
async function linksOf(bytes: Uint8Array): Promise<(string | undefined)[]> {
	const links: (string | undefined)[] = [];
	await editFile(bytes, (file) => {
		const owner = file.names.find((name) => /drawings\/drawing\d*\.xml$/u.test(name))!;
		const targets = new Map(
			named(file.doc(relationshipsPartFor(owner)), 'Relationship').map((node) => [
				attr(node, 'Id'),
				attr(node, 'Target'),
			]),
		);
		for (const node of named(file.doc(owner), 'hlinkClick'))
			links.push(targets.get(attr(node, 'id')));
	});
	return links;
}

/** A link to a cell of the file is a target that starts with `#`, which is no part. */
const faultsIn = async (bytes: Uint8Array) =>
	(await auditPackage(bytes)).filter((fault) => !fault.includes('/#Main!'));

/** What the reader finds in the drawings, and whether each SmartArt still names its saved picture. */
async function shownIn(bytes: Uint8Array) {
	await editFile(bytes, (file) => {
		for (const owner of file.names.filter((name) => /drawings\/drawing\d*\.xml$/u.test(name))) {
			const pictures = new Set(file.links(owner, 'diagramDrawing').map(({ id }) => id));
			for (const { path } of file.links(owner, 'diagramData'))
				for (const node of named(file.doc(path), 'dataModelExt'))
					expect(pictures).toContain(attr(node, 'relId'));
		}
	});
	return (await loadXlsx(bytes)).sheets.map(({ drawings }) =>
		drawings.map((drawing) => [
			drawing.kind,
			drawing.anchor,
			drawing.kind === 'chart' ? [drawing.title, drawing.series] : undefined,
		]),
	);
}

type Files = readonly [Uint8Array, Uint8Array, Uint8Array];
async function mergeBoth([base, one, other]: Files): Promise<Uint8Array[]> {
	const results: Uint8Array[] = [];
	const orders: Files[] = [
		[base, one, other],
		[base, other, one],
	];
	for (const files of orders) {
		const result = await mergeWorkbookSnapshots(...files);
		if (result.status !== 'merged')
			throw new Error(JSON.stringify(result.overlaps?.map(({ where }) => where) ?? result.issues));
		expect(await faultsIn(result.bytes)).toEqual([]);
		results.push(result.bytes);
	}
	return results;
}

const FILES: [string, Change, (own: Session) => unknown][] = [
	['excel-features', shuffled(DRAWING), (own) => own.updateChart(1, 0, { title: 'Mine' })],
	[
		'excel-features',
		shuffled('xl/charts/chart1.xml'),
		(own) => own.updateChart(1, 0, { title: 'Mine' }),
	],
	['openpyxl-features', shuffled(DRAWING), (own) => own.updateChart(1, 1, { title: 'Mine' })],
	['openpyxl-features', shuffled(DRAWING), (own) => own.deleteDrawing(1, 3)],
	[
		'openpyxl-features with other part names',
		all(shuffled(DRAWING), (file) =>
			file.rename(/^xl\/charts\/chart\d+\.xml$/u, [
				'xl/charts/chart3.xml',
				'xl/charts/chart1.xml',
				'xl/charts/chart2.xml',
			]),
		),
		(own) => own.deleteDrawing(1, 0),
	],
	['excel-smartart', shuffled(DRAWING), (own) => own.deleteDrawing(0, 0)],
];

/** The types of the relationships of the drawing. */
async function typesOf(bytes: Uint8Array): Promise<string[]> {
	const types: string[] = [];
	await editFile(bytes, (file) => {
		const owner = file.names.find((name) => /drawings\/drawing\d*\.xml$/u.test(name))!;
		for (const node of named(file.doc(relationshipsPartFor(owner)), 'Relationship'))
			types.push(attr(node, 'Type')!);
	});
	return types.sort();
}

describe('a drawing whose relationships another program numbered anew', () => {
	it.each(FILES)('is not changed by that: %s', async (name, renumber, edit) => {
		const base = await written(fixtureFile(`${name.split(' ')[0]}.xlsx`));
		const mine = await typed(base, 300, edit);
		const theirs = await typed(await written(base, renumber), 302);
		const expected = await typed(await typed(base, 302), 300, edit);
		for (const bytes of await mergeBoth([base, mine, theirs])) {
			expect(await differences(bytes, expected)).toEqual([]);
			expect(await shownIn(bytes)).toEqual(await shownIn(expected));
		}
	});

	it('is not changed by that in the Strict format, which it keeps', async () => {
		const zip = await JSZip.loadAsync(await written(fixtureFile('openpyxl-features.xlsx')));
		await mapStrictPackageParts(zip, 'xl/workbook.xml', 'write');
		const base = await zip.generateAsync({ type: 'uint8array' });
		const relations = 'http://purl.oclc.org/ooxml/officeDocument/relationships';
		const ids: Record<string, string> = { rId1: 'rId2', rId2: 'rId1' };
		const swap: Change = (file) => {
			for (const node of named(file.doc(relationshipsPartFor(DRAWING)), 'Relationship'))
				setAttr(node, 'Id', ids[attr(node, 'Id')!] ?? attr(node, 'Id')!);
			for (const node of everyElement(file.doc(DRAWING)))
				for (const own of Array.from(node.attributes))
					if (own.namespaceURI === relations) own.value = ids[own.value] ?? own.value;
		};
		const mine = await typed(base, 300, (own) => own.updateChart(1, 1, { title: 'Mine' }));
		const theirs = await typed(await written(base, swap), 302);
		expect((await typesOf(base)).every((type) => type.startsWith(relations))).toBe(true);
		for (const [one, other] of [
			[mine, theirs],
			[theirs, mine],
		] as const) {
			const result = await mergeWorkbookSnapshots(base, one, other);
			if (result.status !== 'merged') throw new Error(result.issues.join());
			expect(await shownIn(result.bytes)).toEqual(await shownIn(mine));
			expect(await typesOf(result.bytes)).toEqual(await typesOf(mine));
			expect((await typesOf(result.bytes)).every((type) => type.startsWith(relations))).toBe(true);
		}
	});

	it.each(['mine', 'theirs'] as const)(
		'still asks where both changed it, and takes %s',
		async (side) => {
			const base = await written(fixtureFile('openpyxl-features.xlsx'));
			const edit = (title: string) => (own: Session) => own.updateChart(1, 1, { title });
			const mine = await typed(base, 300, edit('Mine'));
			const theirs = await typed(await written(base, shuffled(DRAWING)), 302, edit('Theirs'));
			const open = await mergeWorkbookSnapshots(base, mine, theirs);
			const overlaps = open.status === 'unresolved' ? open.overlaps! : [];
			expect(overlaps).toHaveLength(1);
			const result = await mergeWorkbookSnapshots(base, mine, theirs, {
				choices: { [overlaps[0]!.id]: side },
			});
			if (result.status !== 'merged') throw new Error(result.issues.join());
			expect(await auditPackage(result.bytes)).toEqual([]);
			const expected = await typed(
				await typed(base, side === 'mine' ? 302 : 300),
				side === 'mine' ? 300 : 302,
				edit(side === 'mine' ? 'Mine' : 'Theirs'),
			);
			expect(await differences(result.bytes, expected)).toEqual([]);
		},
	);
});

describe('links and pictures of a drawing', () => {
	const TARGETS = ['https://example.org/a', '#Main!A1', '#Main!B2', 'https://example.org/a'];
	const start = (...changes: Change[]) =>
		written(fixtureFile('openpyxl-features.xlsx'), all(linked(TARGETS), ...changes));
	/** One relationship for all links to one place, as some programs write them. */
	const shared: Change = (file) => {
		const rels = named(file.doc(relationshipsPartFor(DRAWING)), 'Relationship');
		const last = rels.find((node) => attr(node, 'Id') === 'link3')!;
		remove(last);
		for (const node of named(file.doc(DRAWING), 'hlinkClick'))
			if (attr(node, 'id') === 'link3') setAttr(node, 'id', 'link0');
	};

	it.each([
		['numbered anew', shuffled(DRAWING)],
		['shared', shared],
		['shared and numbered anew', all(shared, shuffled(DRAWING))],
	])('are the same ones when they are %s', async (_name, change) => {
		const base = await start();
		const mine = await typed(base, 300, (own) => own.updateChart(1, 1, { title: 'Mine' }));
		const theirs = await typed(await written(base, change), 302);
		for (const bytes of await mergeBoth([base, mine, theirs])) {
			expect(await linksOf(bytes)).toEqual(TARGETS);
			expect((await loadXlsx(bytes)).sheets[1]!.drawings).toHaveLength(4);
		}
	});

	it('are an edit when only the target of an id changed', async () => {
		const base = await start();
		const swap: Change = (file) => {
			const rels = named(file.doc(relationshipsPartFor(DRAWING)), 'Relationship');
			const [one, other] = ['link1', 'link2'].map((id) =>
				rels.find((node) => attr(node, 'Id') === id)!,
			);
			setAttr(one!, 'Target', TARGETS[2]!);
			setAttr(other!, 'Target', TARGETS[1]!);
		};
		const mine = await typed(await written(base, swap), 300);
		const theirs = await typed(await written(base, shuffled(DRAWING)), 302);
		const swapped = [TARGETS[0], TARGETS[2], TARGETS[1], TARGETS[3]];
		for (const bytes of await mergeBoth([base, mine, theirs]))
			expect(await linksOf(bytes)).toEqual(swapped);
		const edited = await typed(theirs, 304, (own) => own.deleteDrawing(1, 0));
		expect((await mergeWorkbookSnapshots(base, mine, edited)).status).toBe('unresolved');
	});

	it('are the same when equal pictures share one part, and other ones when their bytes differ', async () => {
		const IMAGE = 'xl/media/image1.png';
		const COPY = 'xl/media/image2.png';
		/** The picture names a second part with the same bytes. */
		const twice: Change = (file) => {
			const [blip] = named(file.doc(DRAWING), 'blip');
			file.set(COPY, new Uint8Array());
			file.copy(IMAGE, COPY);
			file.addLink(DRAWING, 'second', `${NS.r}/image`, `/${COPY}`);
			blip!.setAttributeNS(NS.r, 'r:link', 'second');
		};
		const base = await start(twice);
		const one = await written(base, (file) => {
			const links = file.links(DRAWING, 'image');
			const kept = links.find(({ id }) => id !== 'second')!;
			links
				.find(({ id }) => id === 'second')!
				.node.parentNode!.removeChild(links.find(({ id }) => id === 'second')!.node);
			named(file.doc(DRAWING), 'blip')[0]!.setAttributeNS(NS.r, 'r:link', kept.id);
			file.drop(COPY);
		});
		const mine = await typed(base, 300, (own) => own.updateChart(1, 1, { title: 'Mine' }));
		await mergeBoth([base, mine, await typed(one, 302)]);
		const other = await written(base, (file) => file.zip.file(COPY, new Uint8Array([1, 2, 3])));
		expect((await mergeWorkbookSnapshots(base, mine, await typed(other, 302))).status).toBe(
			'unresolved',
		);
	});

	it('keep an id that the markup names in a way that is not known', async () => {
		const base = await start((file) =>
			named(file.doc(DRAWING), 'cNvPr')[1]!.setAttribute('title', 'link1'),
		);
		const swap: Change = (file) => {
			const rels = named(file.doc(relationshipsPartFor(DRAWING)), 'Relationship');
			for (const node of rels) {
				const id = attr(node, 'Id');
				if (id === 'link1') setAttr(node, 'Target', TARGETS[2]!);
				if (id === 'link2') setAttr(node, 'Target', TARGETS[1]!);
			}
			for (const node of named(file.doc(DRAWING), 'hlinkClick'))
				if (attr(node, 'id') === 'link1') setAttr(node, 'id', 'link2');
				else if (attr(node, 'id') === 'link2') setAttr(node, 'id', 'link1');
		};
		const mine = await typed(base, 300, (own) => own.updateChart(1, 1, { title: 'Mine' }));
		const theirs = await typed(await written(base, swap), 302);
		expect((await mergeWorkbookSnapshots(base, mine, theirs)).status).toBe('unresolved');
	});
});
