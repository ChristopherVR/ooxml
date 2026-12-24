import type JSZip from 'jszip';
import { buildContentTypesXml, parseContentTypes } from '../../../../opc/content-types';
import { partNameKey } from '../../../../opc/part-names';
import {
	buildRelationshipsXml,
	parseRelationships,
	relationshipsPartFor,
	resolvePartPath,
	type Relationship,
} from '../../../../opc/relationships';
import { buildXml, elements, parseXml, type XmlElement } from '../../../../xml/index';
import { openPptxZip } from '../../utils/zip-open';

const PRESENTATION = 'ppt/presentation.xml';
const CONTENT_TYPES = '[Content_Types].xml';
const PRESENTATION_TYPE =
	'application/vnd.openxmlformats-officedocument.presentationml.presentation.main+xml';

/** What a file with one slide keeps of the package itself: no signatures, ribbons or preview. */
const PACKAGE_RELATIONSHIPS = new Set(['officeDocument', 'core-properties', 'custom-properties']);
/** What it keeps of the presentation: no macros, view settings or data of the whole deck. */
const PRESENTATION_RELATIONSHIPS = new Set([
	'slide',
	'slideMaster',
	'notesMaster',
	'handoutMaster',
	'theme',
	'presProps',
	'tableStyles',
	'font',
	'commentAuthors',
	'authors',
]);
const ZOOM =
	/^http:\/\/schemas\.microsoft\.com\/office\/powerpoint\/\d+\/(?:slide|section|summary)zoom$/u;

const kindOf = ({ type }: Relationship) => type.slice(type.lastIndexOf('/') + 1);
const relationshipIds = (element: XmlElement) =>
	Array.from(element.attributes)
		.filter(({ namespaceURI }) =>
			/\/officeDocument(?:\/2006)?\/relationships$/u.test(namespaceURI ?? ''),
		)
		.map(({ value }) => value);
const descendants = (root: XmlElement) =>
	Array.from(root.getElementsByTagName('*')) as XmlElement[];

/** Removes an element, and the lists around it that this leaves empty. */
function removeWithEmptyLists(element: XmlElement): void {
	const parent = element.parentNode as XmlElement | null;
	parent?.removeChild(element);
	if (parent && /Lst$/u.test(parent.localName ?? '') && elements(parent).length === 0)
		removeWithEmptyLists(parent);
}

/** The presentation part with one slide, and without what names slides or parts that are gone. */
function trimPresentation(root: XmlElement, slideId: XmlElement, gone: ReadonlySet<string>): void {
	for (const element of descendants(root)) {
		const { localName } = element;
		if (
			(localName === 'sldId' && element !== slideId && element.parentNode === slideId.parentNode) ||
			localName === 'custShowLst'
		)
			element.parentNode?.removeChild(element);
		// The sections name slides of the deck.
		else if (
			localName === 'ext' &&
			elements(element).some((child) => child.localName === 'sectionLst')
		)
			removeWithEmptyLists(element);
		else if (relationshipIds(element).some((id) => gone.has(id))) removeWithEmptyLists(element);
	}
}

/** Takes the links and zooms to slides that are gone out of a part. Whether it changed. */
function trimLinks(root: XmlElement, gone: ReadonlySet<string>): boolean {
	let changed = false;
	for (const element of descendants(root)) {
		const parent = element.parentNode;
		if (!parent) continue;
		if (element.localName === 'AlternateContent') {
			// A zoom shows as its picture.
			const zoom = descendants(element).some(({ attributes }) =>
				Array.from(attributes).some(({ name, value }) => name === 'uri' && ZOOM.test(value)),
			);
			if (!zoom) continue;
			const fallback = elements(element).find(({ localName }) => localName === 'Fallback');
			for (const child of fallback ? elements(fallback) : []) parent.insertBefore(child, element);
			parent.removeChild(element);
			changed = true;
		} else if (
			/^ppaction:\/\/customshow/iu.test(element.getAttribute('action') ?? '') ||
			relationshipIds(element).some((id) => gone.has(id))
		) {
			parent.removeChild(element);
			changed = true;
		}
	}
	return changed;
}

/** Parts that can hold a link to a slide or a custom show, SmartArt and drawings in charts included. */
const LINKING_PART =
	/^ppt\/(?:slides|slideLayouts|slideMasters|notesSlides|handoutMasters|diagrams|drawings)\/[^/]+\.xml$|\/presProps\.xml$/iu;

/**
 * A copy of a presentation with one of its slides, for handing that slide on. Its masters, theme,
 * notes, comments, media, embedded fonts and table styles stay. Nothing of the other slides is left
 * in the file; links to them and to custom shows do nothing any more, and a zoom becomes its
 * picture. Macros, signatures, sections, custom shows and view settings are left out.
 */
export async function singleSlidePackage(
	source: Uint8Array,
	/** Position of the slide, from 0. */
	index: number,
): Promise<Uint8Array> {
	const zip = await openPptxZip(source);
	// Part names ignore case, and a relationship may spell one its own way.
	const names = new Map(Object.keys(zip.files).map((name) => [partNameKey(name), name]));
	const text = async (part: string) =>
		zip.file(names.get(partNameKey(part)) ?? part)?.async('string');
	const presentationXml = await text(PRESENTATION);
	if (!presentationXml) throw new Error('The presentation part is missing');
	const presentation = parseXml(presentationXml);
	const root = presentation.documentElement;
	const slideList = elements(root).find(({ localName }) => localName === 'sldIdLst');
	const slideId =
		slideList && elements(slideList).filter(({ localName }) => localName === 'sldId')[index];
	const all = parseRelationships(await text(relationshipsPartFor(PRESENTATION)));
	const slideRelationship = slideId && relationshipIds(slideId)[0];
	const slide = slideRelationship === undefined ? undefined : all.get(slideRelationship);
	if (!slideId || !slide) throw new Error('The presentation has no such slide');
	const slidePart = resolvePartPath(PRESENTATION, slide.target);
	const isGone = (base: string, relationship: Relationship) =>
		kindOf(relationship) === 'slide' &&
		relationship.mode !== 'External' &&
		partNameKey(resolvePartPath(base, relationship.target)) !== partNameKey(slidePart);

	/** The names of the entries that stay. */
	const keep = new Set<string>([CONTENT_TYPES]);
	const queue: string[] = [];
	const reach = (base: string, relationships: Iterable<Relationship>) => {
		for (const { mode, target } of relationships)
			if (mode !== 'External') queue.push(resolvePartPath(base, target.split('#')[0]!));
	};
	/** Writes the relationships of a part that stay. */
	const write = (part: string, relationships: ReadonlyMap<string, Relationship>) => {
		const name = names.get(partNameKey(part)) ?? part;
		zip.file(name, buildRelationshipsXml(relationships));
		keep.add(name);
	};

	const packageRelationships = new Map(
		[...parseRelationships(await text('_rels/.rels'))].filter(([, relationship]) =>
			PACKAGE_RELATIONSHIPS.has(kindOf(relationship)),
		),
	);
	write('_rels/.rels', packageRelationships);
	reach('', packageRelationships.values());

	const kept = new Map(
		[...all].filter(
			([id, relationship]) =>
				PRESENTATION_RELATIONSHIPS.has(kindOf(relationship)) &&
				(kindOf(relationship) !== 'slide' || id === slideRelationship),
		),
	);
	trimPresentation(root, slideId, new Set([...all.keys()].filter((id) => !kept.has(id))));
	zip.file(PRESENTATION, buildXml(presentation));
	write(relationshipsPartFor(PRESENTATION), kept);
	keep.add(PRESENTATION);
	reach(PRESENTATION, kept.values());

	for (let target = queue.pop(); target !== undefined; target = queue.pop()) {
		const part = names.get(partNameKey(target));
		if (part === undefined || keep.has(part)) continue;
		keep.add(part);
		const relationshipsPart = relationshipsPartFor(part);
		const relationships = parseRelationships(await text(relationshipsPart));
		const gone = new Set(
			[...relationships].filter(([, item]) => isGone(part, item)).map(([id]) => id),
		);
		for (const id of gone) relationships.delete(id);
		// A slide show of some slides, and a link or a zoom on any slide, layout or master.
		if (gone.size > 0 || LINKING_PART.test(part)) await trimPart(zip, part, gone);
		if (relationships.size > 0) write(relationshipsPart, relationships);
		reach(part, relationships.values());
	}

	const known = new Set([...keep].map(partNameKey));
	// Removing a folder would remove what is in it.
	for (const [name, { dir }] of Object.entries(zip.files))
		if (!dir && !known.has(partNameKey(name))) zip.remove(name);
	const types = parseContentTypes(await text(CONTENT_TYPES));
	for (const name of [...types.overrides.keys()])
		if (!known.has(partNameKey(name.replace(/^\//u, '')))) types.overrides.delete(name);
	types.overrides.set(`/${PRESENTATION}`, PRESENTATION_TYPE);
	zip.file(CONTENT_TYPES, buildContentTypesXml(types));
	return zip.generateAsync({ type: 'uint8array', compression: 'DEFLATE' });
}

async function trimPart(zip: JSZip, part: string, gone: ReadonlySet<string>): Promise<void> {
	const xml = await zip.file(part)?.async('string');
	if (!xml) return;
	const document = parseXml(xml);
	const root = document.documentElement;
	let changed = trimLinks(root, gone);
	if (root.localName === 'presentationPr')
		for (const element of descendants(root))
			if (/^(?:custShow|sldRg)$/u.test(element.localName)) {
				element.parentNode?.removeChild(element);
				changed = true;
			}
	if (changed) zip.file(part, buildXml(document));
}
