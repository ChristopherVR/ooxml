import { describe, expect, it } from 'vitest';
import type { MergeSide } from '../../text/merge-overlap';
import {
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
} from '../../test-support/merge-files';
import { mergePptxSnapshots } from '../merge-snapshots';

const MAIN = 'ppt/presentation.xml';
const RELS = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
type Random = (below: number) => number;
const pickOne = <T>(list: readonly T[], random: Random): T | undefined =>
	list.length ? list[random(list.length)] : undefined;

let serial = 0;
const word = (name: string) => `Zq${name}${(serial++).toString(36)}`;
const show = (file: EditedFile) =>
	named(file.doc(MAIN), 'sldId').filter((node) => node.parentNode!.nodeName === 'p:sldIdLst');
const pathOf = (file: EditedFile, entry: Element) =>
	file.links(MAIN, 'slide').find(({ id }) => id === entry.getAttributeNS(RELS, 'id'))!.path;
/** The slides both authors work on. */
const slides = (file: EditedFile) =>
	show(file)
		.slice(0, 6)
		.map((entry) => ({ entry, path: pathOf(file, entry) }));
const shapes = (file: EditedFile, path: string) =>
	named(file.doc(path), 'spTree').flatMap((tree) =>
		Array.from(tree.childNodes).filter((node): node is Element =>
			/^p:(?:sp|pic|graphicFrame|cxnSp|grpSp)$/u.test(node.nodeName),
		),
	);

/** What an author does to a deck; each writes words that are nowhere else. */
const EDITS: readonly ((file: EditedFile, name: string, random: Random) => void)[] = [
	function rewrite(file, name, random) {
		const text = pickOne(named(file.doc(pickOne(slides(file), random)!.path), 't'), random);
		if (text) text.textContent = `${text.textContent} ${word(name)}`;
	},
	function moveShape(file, _name, random) {
		const off = pickOne(named(file.doc(pickOne(slides(file), random)!.path), 'off'), random);
		if (off) off.setAttribute('x', String(1000 * (1 + random(500))));
	},
	function removeShape(file, _name, random) {
		const { path } = pickOne(slides(file), random)!;
		const shape = pickOne(shapes(file, path), random);
		// An animated one goes with its animation, which is the slide's.
		if (shape && !named(file.doc(path), 'timing').length) remove(shape);
	},
	function addShape(file, name, random) {
		const { path } = pickOne(slides(file), random)!;
		const shape = shapes(file, path).find((own) => texts(own).length && own.localName === 'sp');
		if (!shape) return;
		const ids = named(file.doc(path), 'cNvPr').map((node) => Number(node.getAttribute('id')));
		const copy = shape.cloneNode(true) as Element;
		named(copy, 'cNvPr')[0]!.setAttribute('id', String(Math.max(...ids) + 1));
		for (const own of named(copy, 'creationId')) remove(own);
		texts(copy).forEach((text, at) => (text.textContent = at ? '' : word(name)));
		insertAfter(shape, copy);
	},
	function removeSlide(file, _name, random) {
		const { entry, path } = pickOne(slides(file), random)!;
		const id = entry.getAttribute('id');
		for (const { node, path: own } of file.links(MAIN, 'slide')) if (own === path) remove(node);
		for (const node of named(file.doc(MAIN), 'sldId'))
			if (node.getAttribute('id') === id) remove(node);
		// Links to it, as PowerPoint leaves none.
		for (const { path: other } of show(file).map((own) => ({ path: pathOf(file, own) })))
			for (const link of file.links(other, 'slide'))
				if (link.path === path) {
					for (const node of named(file.doc(other), 'hlinkClick'))
						if (node.getAttributeNS(RELS, 'id') === link.id) remove(node);
					remove(link.node);
				}
		file.prune();
	},
	function moveSlide(file, _name, random) {
		const [from, to] = [pickOne(slides(file), random)!, pickOne(slides(file), random)!];
		if (from.entry !== to.entry && !named(file.doc(MAIN), 'section').length)
			insertAfter(to.entry, from.entry);
	},
	function addSlide(file, name, random) {
		const { entry, path } = pickOne(slides(file), random)!;
		const layout = file.links(path, 'slideLayout')[0]!;
		const numbers = file.names.flatMap((own) =>
			[...own.matchAll(/slides\/slide(\d+)\.xml$/gu)].map(([, number]) => Number(number)),
		);
		const next = `ppt/slides/slide${Math.max(...numbers) + 1}.xml`;
		file.set(
			next,
			`<p:sld xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"><p:cSld><p:spTree><p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr><p:grpSpPr/><p:sp><p:nvSpPr><p:cNvPr id="2" name="Box"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr><p:spPr/><p:txBody><a:bodyPr/><a:p><a:r><a:t>${word(name)}</a:t></a:r></a:p></p:txBody></p:sp></p:spTree></p:cSld></p:sld>`,
		);
		file.set(
			next.replace('slides/', 'slides/_rels/') + '.rels',
			`<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="${RELS}/slideLayout" Target="../${layout.path.slice(4)}"/></Relationships>`,
		);
		file.addType(next, 'application/vnd.openxmlformats-officedocument.presentationml.slide+xml');
		file.addLink(MAIN, 'rId900', `${RELS}/slide`, next.slice(4));
		const own = entry.cloneNode(true) as Element;
		const ids = named(file.doc(MAIN), 'sldId').map((node) => Number(node.getAttribute('id')));
		own.setAttribute('id', String(Math.max(...ids) + 1));
		setAttr(own, 'id', String(Math.max(...ids) + 1));
		own.setAttributeNS(RELS, 'r:id', 'rId900');
		insertAfter(entry, own);
		file.renumber(MAIN, 300);
		for (const list of named(file.doc(MAIN), 'section').slice(0, 1)) {
			const sample = named(list, 'sldId')[0]!.cloneNode(true) as Element;
			sample.setAttribute('id', own.getAttribute('id')!);
			named(list, 'sldIdLst')[0]!.appendChild(sample);
		}
	},
	function notes(file, name, random) {
		const [own] = file.links(pickOne(slides(file), random)!.path, 'notesSlide');
		const text = own && pickOne(texts(file.doc(own.path)), random);
		if (text) text.textContent = `${text.textContent} ${word(name)}`;
	},
	function diagram(file, name, random) {
		const path = pickOne(
			file.names.filter((own) => /diagrams\/data\d+\.xml$/u.test(own)),
			random,
		);
		const text = path && pickOne(texts(file.doc(path)), random);
		if (text) text.textContent = word(name);
	},
	function chart(file, _name, random) {
		const path = pickOne(
			file.names.filter((own) => /charts\/chart\d+\.xml$/u.test(own)),
			random,
		);
		const value = path && pickOne(named(file.doc(path), 'v'), random);
		if (value) value.textContent = String(random(1000));
	},
	function layoutSwitch(file, _name, random) {
		const { path } = pickOne(slides(file), random)!;
		const [link] = file.links(path, 'slideLayout');
		const layouts = file.names.filter((own) => /slideLayouts\/slideLayout\d+\.xml$/u.test(own));
		link!.node.setAttribute('Target', `../${pickOne(layouts, random)!.slice(4)}`);
	},
	function theme(file, _name, random) {
		const color = pickOne(named(file.doc('ppt/theme/theme1.xml'), 'srgbClr'), random)!;
		color.setAttribute('val', `00000${random(9)}`);
	},
	function resave(file, _name, random) {
		file.renumber(MAIN, 1 + random(90));
		file.renumber(pickOne(slides(file), random)!.path, 1 + random(20));
	},
];

describe.each(['product-launch-keynote', 'data-story-ridership'])(
	'merging random edits of a real deck: %s',
	(name) => {
		const deck = repositoryFile(`samples/pptx/${name}.pptx`);
		const marked = editFile(deck, (file) => {
			for (const path of file.names)
				if (/^ppt\/(?:slides|notesSlides)\/\w+\.xml$/u.test(path))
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
				const edit = (author: string) =>
					editFile(base, (file) => {
						for (let count = 1 + random(6); count; count--) {
							const own = pickOne(EDITS, random)!;
							log.push(`${author} ${own.name}`);
							own(file, author, random);
						}
						// PowerPoint numbers slides by their place in the show, and all else as it comes.
						if (random(2)) {
							file.rename(
								/^ppt\/slides\/slide\d+\.xml$/u,
								show(file).map((entry) => pathOf(file, entry)),
							);
							for (const kind of ['charts/chart', 'notesSlides/notesSlide', 'media/image'])
								file.rename(
									new RegExp(`^ppt/${kind}\\d+\\.`, 'u'),
									[...file.names].sort(() => random(3) - 1),
								);
							file.renumber(MAIN, 1);
						}
					});
				const files = [base, await edit('M'), await edit('T')] as const;
				const known = new Set((await Promise.all(files.map(auditPackage))).flat());
				const marks = await Promise.all(files.map(countMarks));
				for (const plan of ['mine', 'theirs', 'mixed'] as const) {
					const choices: Record<string, MergeSide> = {};
					let asked = 0;
					let result = await mergePptxSnapshots(...files, { choices });
					for (let round = 0; round < 6 && result.status === 'unresolved'; round++) {
						expect(result.overlaps, `${log.join()}\n${result.issues.join('\n')}`).toBeDefined();
						for (const { id, where } of result.overlaps!) {
							// Something smaller than the file can always be chosen here.
							expect(where).not.toBe('Whole document');
							choices[id] ??= plan === 'mixed' ? (random(2) ? 'mine' : 'theirs') : plan;
							asked++;
						}
						result = await mergePptxSnapshots(...files, { choices });
					}
					if (result.status !== 'merged') throw new Error(`${log.join()}: ${result.issues.join()}`);
					const faults = (await auditPackage(result.bytes)).filter((fault) => !known.has(fault));
					expect(faults, `${plan} of ${log.join()}`).toEqual([]);
					expect(
						wrongMarks(
							marks,
							await countMarks(result.bytes),
							plan === 'mixed' ? undefined : plan,
							asked > 0,
						),
						`${plan} of ${log.join()}`,
					).toEqual([]);
				}
			},
			60_000,
		);
	},
);
