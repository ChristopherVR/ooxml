// Test-only: what two people do to one Word file or presentation so that a save has to ask, each
// from a real file of the repository. The tests merge them, and Office can open what comes out.
import { NS } from '../xml/namespaces';
import { buildXml } from '../xml/xml';
import {
	attr,
	editFile,
	insertAfter,
	named,
	remove,
	repositoryFile,
	setAttr,
	texts,
	type EditedFile,
} from './merge-files';

type Edit = (file: EditedFile) => void;
export interface MergeCase {
	name: string;
	type: 'docx' | 'pptx';
	/** The base, from a file in the repository. */
	base: () => Uint8Array | Promise<Uint8Array>;
	mine: Edit;
	theirs: Edit;
	/** Where the overlaps are, in English. */
	where: readonly string[];
}

const DOC = 'word/document.xml';
const SHOW = 'ppt/presentation.xml';
const report = () => repositoryFile('samples/docx/technical-report.docx');
const deck = () => repositoryFile('samples/pptx/product-launch-keynote.pptx');

/** The paragraph that starts with some words. */
const paragraph = (file: EditedFile, start: string, path = DOC) =>
	named(file.doc(path), 'p').find((p) => p.textContent!.startsWith(start))!;
const write = (p: Element, text: string) =>
	texts(p).forEach((node, at) => (node.textContent = at ? '' : text));
const replaceIn = (file: EditedFile, path: string, from: string, to: string) => {
	const node = texts(file.doc(path)).find((own) => own.textContent!.includes(from))!;
	node.textContent = node.textContent!.replace(from, to);
};
/** Cuts a paragraph in two before some words of its first run. */
const split = (p: Element, at: string) => {
	const first = texts(p).find((node) => node.textContent!.includes(at))!;
	const [before, after] = first.textContent!.split(at) as [string, string];
	const next = p.cloneNode(true) as Element;
	const run = first.parentNode as Element;
	const index = named(p, 'r').indexOf(run);
	first.textContent = before.trimEnd();
	named(p, 'r').forEach((own, i) => i > index && remove(own));
	named(next, 'r').forEach((own, i) => i < index && remove(own));
	texts(next)[0]!.textContent = at + after;
	insertAfter(p, next);
};
const SUMMARY = 'The Greywharf tidal energy pilot is';
const EXPORTED = 'In that year the array exported';

/** The slides in the order of the show; sections list them again. */
const entriesOf = (file: EditedFile) =>
	named(file.doc(SHOW), 'sldId').filter(
		(node) => node.parentNode!.parentNode === file.doc(SHOW).documentElement,
	);
const slidePath = (file: EditedFile, number: number) => {
	const entry = entriesOf(file)[number - 1]!;
	return file.links(SHOW, 'slide').find(({ id }) => id === entry.getAttributeNS(NS.r, 'id'))!.path;
};
const shape = (file: EditedFile, slide: number, name: string) => {
	const properties = named(file.doc(slidePath(file, slide)), 'cNvPr').find(
		(node) => node.getAttribute('name') === name,
	)!;
	return properties.parentNode!.parentNode as Element;
};
const removeSlide = (file: EditedFile, number: number) => {
	const entry = entriesOf(file)[number - 1]!;
	const link = file.links(SHOW, 'slide').find(({ id }) => id === entry.getAttributeNS(NS.r, 'id'))!;
	for (const own of named(file.doc(SHOW), 'sldId'))
		if (own.getAttribute('id') === entry.getAttribute('id')) remove(own);
	remove(link.node);
	file.prune();
	// PowerPoint numbers the slides that are left anew.
	const paths = entriesOf(file).map((_, at) => slidePath(file, at + 1));
	file.rename(/^ppt\/slides\/slide\d+\.xml$/u, paths);
};
const addSlide = (file: EditedFile, after: number, title: string) => {
	const entry = entriesOf(file)[after - 1]!;
	const from = slidePath(file, 2);
	const next = 'ppt/slides/slide14.xml';
	const doc = file.doc(from).cloneNode(true) as Document;
	write(
		named(doc, 'sp').find((own) => named(own, 'cNvPr')[0]!.getAttribute('name') === 'Title 2')!,
		title,
	);
	file.set(next, buildXml(doc));
	const layout = file.links(from, 'slideLayout')[0]!.node.getAttribute('Target')!;
	file.set(
		'ppt/slides/_rels/slide14.xml.rels',
		`<Relationships xmlns="${NS.rels}"><Relationship Id="rId1" Type="${NS.r}/slideLayout" Target="${layout}"/></Relationships>`,
	);
	file.addType(next, 'application/vnd.openxmlformats-officedocument.presentationml.slide+xml');
	file.addLink(SHOW, 'rId90', `${NS.r}/slide`, 'slides/slide14.xml');
	const own = entry.cloneNode(true) as Element;
	own.setAttribute('id', '269');
	own.setAttributeNS(NS.r, 'r:id', 'rId90');
	insertAfter(entry, own);
	const listed = named(file.doc(SHOW), 'sldId').find(
		(node) => node !== entry && node.getAttribute('id') === entry.getAttribute('id'),
	);
	if (listed) insertAfter(listed, listed.cloneNode(true) as Element).setAttribute('id', '269');
};

const chartValue =
	(path: string, value: string): Edit =>
	(file) => {
		const points = named(file.doc(path), 'v');
		points.at(-1)!.textContent = value;
	};
const RIBBON = 'http://schemas.microsoft.com/office/2007/relationships/ui/extensibility';
const ribbon = (label: string) =>
	`<customUI xmlns="http://schemas.microsoft.com/office/2009/07/customui"><ribbon><tabs><tab id="review" label="${label}"><group id="tools" label="Tools"><button idMso="Bold"/></group></tab></tabs></ribbon></customUI>`;
const ribbonItem = 'customUI/customUI14.xml';

export const MERGE_CASES: readonly MergeCase[] = [
	{
		name: 'word-split-paragraph',
		type: 'docx',
		base: report,
		mine: (file) => split(paragraph(file, SUMMARY), 'This report covers'),
		theirs: (file) => replaceIn(file, DOC, 'four turbines', 'five turbines'),
		where: ['Paragraph 11 to 12'],
	},
	{
		name: 'word-joined-paragraphs',
		type: 'docx',
		base: report,
		mine(file) {
			const [p, next] = [paragraph(file, SUMMARY), paragraph(file, EXPORTED)];
			for (const run of named(next, 'r')) p.appendChild(run);
			remove(next);
		},
		theirs: (file) => replaceIn(file, DOC, '5,311 MWh', '5,312 MWh'),
		where: ['Paragraph 11'],
	},
	{
		name: 'word-moved-paragraph',
		type: 'docx',
		base: report,
		mine: (file) => {
			insertAfter(paragraph(file, EXPORTED), paragraph(file, SUMMARY));
		},
		theirs: (file) => replaceIn(file, DOC, 'four turbines', 'five turbines'),
		where: ['Paragraph 12'],
	},
	{
		name: 'word-chart',
		type: 'docx',
		base: report,
		mine: chartValue('word/charts/chart1.xml', '12'),
		theirs: chartValue('word/charts/chart1.xml', '640'),
		where: ['Paragraph 224, chart Chart 4'],
	},
	{
		name: 'word-smartart',
		type: 'docx',
		base: () => repositoryFile('e2e/docx/support/smartart-word.docx'),
		mine(file) {
			for (const part of ['data1', 'drawing1'])
				replaceIn(file, `word/diagrams/${part}.xml`, 'Beta', 'Mine');
		},
		theirs(file) {
			for (const part of ['data1', 'drawing1'])
				replaceIn(file, `word/diagrams/${part}.xml`, 'Gamma', 'Theirs');
			file.renumber(DOC, 20);
			for (const node of named(file.doc('word/diagrams/data1.xml'), 'dataModelExt'))
				node.setAttribute('relId', file.links(DOC, 'diagramDrawing')[0]!.id);
		},
		where: ['Paragraph 2, SmartArt Diagram 1'],
	},
	{
		name: 'word-picture',
		type: 'docx',
		base: report,
		mine: (file) => file.copy('word/media/flow-map.png', 'word/media/site-plan.png'),
		theirs: (file) => file.copy('word/media/cover.png', 'word/media/site-plan.png'),
		where: ['Paragraph 131, picture Site plan'],
	},
	{
		name: 'word-picture-copied-and-removed',
		type: 'docx',
		base: report,
		// One version uses the picture again, the other removes it with its relationship.
		mine(file) {
			const drawing = named(file.doc(DOC), 'drawing')[1]!;
			let p = drawing.parentNode as Element;
			while (p.localName !== 'p') p = p.parentNode as Element;
			const copy = insertAfter(paragraph(file, SUMMARY), p.cloneNode(true) as Element);
			named(copy, 'docPr')[0]!.setAttribute('id', '900');
		},
		theirs(file) {
			const drawing = named(file.doc(DOC), 'drawing')[1]!;
			let p = drawing.parentNode as Element;
			while (p.localName !== 'p') p = p.parentNode as Element;
			for (const own of named(p, 'r')) remove(own);
			remove(file.links(DOC, 'image').find(({ path }) => path.endsWith('site-plan.png'))!.node);
			file.prune();
		},
		where: [],
	},
	{
		name: 'word-settings-and-theme-and-paragraph',
		type: 'docx',
		base: report,
		mine(file) {
			replaceIn(file, DOC, 'four turbines', 'five turbines');
			setAttr(named(file.doc('word/theme/theme1.xml'), 'srgbClr')[0]!, 'val', '112233');
			setAttr(named(file.doc('word/settings.xml'), 'defaultTabStop')[0]!, 'val', '700');
		},
		theirs(file) {
			replaceIn(file, DOC, 'four turbines', 'six turbines');
			setAttr(named(file.doc('word/theme/theme1.xml'), 'srgbClr')[0]!, 'val', '445566');
			setAttr(named(file.doc('word/settings.xml'), 'defaultTabStop')[0]!, 'val', '800');
			replaceIn(file, DOC, 'Turbine availability', 'Availability');
		},
		where: ['Paragraph 11 to 12', 'Settings', 'Settings theme'],
	},
	{
		name: 'word-header-removed-and-edited',
		type: 'docx',
		base: report,
		mine(file) {
			const { id, node } = file
				.links(DOC, 'header')
				.find(({ path }) => path.endsWith('header2.xml'))!;
			for (const own of named(file.doc(DOC), 'headerReference'))
				if (own.getAttributeNS(NS.r, 'id') === id) remove(own);
			remove(node);
			file.prune();
		},
		theirs: (file) => replaceIn(file, 'word/header2.xml', 'First-year', 'Second-year'),
		where: ['Section 4, header default'],
	},
	{
		name: 'word-footnote-removed-and-paragraph-edited',
		type: 'docx',
		base: report,
		mine(file) {
			const reference = named(file.doc(DOC), 'footnoteReference')[0]!;
			const id = attr(reference, 'id');
			remove(reference.parentNode as Element);
			for (const node of named(file.doc('word/footnotes.xml'), 'footnote'))
				if (attr(node, 'id') === id) remove(node);
		},
		theirs(file) {
			const id = attr(named(file.doc(DOC), 'footnoteReference')[0]!, 'id');
			const note = named(file.doc('word/footnotes.xml'), 'footnote').find(
				(node) => attr(node, 'id') === id,
			)!;
			const text = texts(note).at(-1)!;
			text.textContent = `${text.textContent} Checked again.`;
		},
		where: ['Paragraph 118'],
	},
	{
		name: 'word-ribbon',
		type: 'docx',
		base: () =>
			editFile(report(), (file) => {
				file.set(ribbonItem, ribbon('Review'));
				file.addLink('', 'rId50', RIBBON, ribbonItem);
			}),
		mine: (file) => file.set(ribbonItem, ribbon('Mine')),
		theirs: (file) => file.set(ribbonItem, ribbon('Theirs')),
		where: ['Ribbon'],
	},
	{
		name: 'powerpoint-slide-removed-and-edited',
		type: 'pptx',
		base: deck,
		mine: (file) => removeSlide(file, 4),
		theirs: (file) => write(shape(file, 4, 'Title 2'), 'Their new title'),
		where: ['Slide 4'],
	},
	{
		name: 'powerpoint-slides-added-by-both',
		type: 'pptx',
		base: deck,
		mine: (file) => addSlide(file, 2, 'My new slide'),
		theirs: (file) => addSlide(file, 5, 'Their new slide'),
		where: [],
	},
	{
		name: 'powerpoint-chart',
		type: 'pptx',
		base: deck,
		mine: chartValue('ppt/charts/chart1.xml', '1.5'),
		theirs: chartValue('ppt/charts/chart1.xml', '4.5'),
		where: ['Slide 7, Forecast error by lead time'],
	},
	{
		name: 'powerpoint-smartart',
		type: 'pptx',
		base: deck,
		mine: (file) => editDiagram(file, 0, 'Mine'),
		theirs: (file) => editDiagram(file, 1, 'Theirs'),
		where: ['Slide 5, How Aerie works'],
	},
	{
		name: 'powerpoint-shape-removed-and-animated',
		type: 'pptx',
		base: deck,
		mine: (file) => remove(shape(file, 2, 'Forecast point')),
		theirs(file) {
			const timing = named(file.doc(slidePath(file, 3)), 'timing')[0]!.cloneNode(true) as Element;
			for (const target of named(timing, 'spTgt')) target.setAttribute('spid', '8');
			for (const build of named(timing, 'bldLst')) remove(build);
			const slide = file.doc(slidePath(file, 2));
			const after = named(slide, 'transition')[0] ?? named(slide, 'clrMapOvr')[0]!;
			insertAfter(after, slide.importNode(timing, true) as Element);
		},
		where: ['Slide 2, Forecast point'],
	},
	{
		name: 'powerpoint-table-row',
		type: 'pptx',
		base: deck,
		mine: (file) => remove(named(shape(file, 6, 'Sensor specifications'), 'tr')[2]!),
		theirs: (file) =>
			write(named(named(shape(file, 6, 'Sensor specifications'), 'tr')[2]!, 'tc')[1]!, 'Theirs'),
		where: ['Slide 6, Sensor specifications, row 3'],
	},
	{
		name: 'powerpoint-properties-and-theme-and-text',
		type: 'pptx',
		base: deck,
		mine(file) {
			write(shape(file, 2, 'Title 2'), 'My title');
			file.doc('ppt/presProps.xml').documentElement.appendChild(showProperties(file, '1'));
			named(file.doc('ppt/theme/theme1.xml'), 'srgbClr')[2]!.setAttribute('val', '112233');
		},
		theirs(file) {
			write(shape(file, 2, 'Title 2'), 'Their title');
			file.doc('ppt/presProps.xml').documentElement.appendChild(showProperties(file, '0'));
			named(file.doc('ppt/theme/theme1.xml'), 'srgbClr')[2]!.setAttribute('val', '445566');
		},
		where: ['Master 1, settings theme', 'Slide 2, Title 2, paragraph 1 to 3', 'Settings presProps'],
	},
];

function showProperties(file: EditedFile, loop: string): Element {
	const doc = file.doc('ppt/presProps.xml');
	for (const old of named(doc, 'showPr')) remove(old);
	const node = doc.createElementNS(NS.p, 'p:showPr');
	node.setAttribute('loop', loop);
	node.setAttribute('showNarration', '1');
	node.appendChild(doc.createElementNS(NS.p, 'p:present'));
	return node;
}
/** The text of one item of the SmartArt, in its data and in the drawing kept with it. */
function editDiagram(file: EditedFile, at: number, text: string): void {
	const node = texts(file.doc('ppt/diagrams/data1.xml')).filter((own) => own.textContent!.trim())[
		at
	]!;
	const old = node.textContent!;
	node.textContent = text;
	for (const own of texts(file.doc('ppt/diagrams/drawing1.xml')))
		if (own.textContent === old) own.textContent = text;
}

/** The base and both versions of a case. */
export async function filesOf(
	entry: MergeCase,
): Promise<readonly [Uint8Array, Uint8Array, Uint8Array]> {
	const base = await entry.base();
	return [base, await editFile(base, entry.mine), await editFile(base, entry.theirs)];
}
