import JSZip from 'jszip';
import { openPptxZip } from '../../utils/zip-open';
import { buildBlankPresentationArchive } from './PresentationBuilder';
import { PptxHandler } from '../../PptxHandler';
import { clonePartGraph, relativePartTarget } from '../../../../opc/clone-part-graph';
import { inspectVbaPackage, zipPackageReader } from '../../../../opc/vba-part';
import { requireSameMacroRelationships } from '../../../../opc/vba-edit-apply';
import { inspectPackageSignatures } from '../../../../opc/signature/package';
import {
	buildRelationshipsXml,
	nextRelationshipId,
	parseRelationships,
	relationshipsPartFor,
	resolvePartPath,
} from '../../../../opc/relationships';
import { buildXml, elements, first, parseXml, type XmlElement } from '../../../../xml/index';
import type { DeckImport } from './deck-import';
import type { FontLeftOut } from './import-embedded-fonts';

export interface ImportSlidePackageOptions {
	/** Source slide indexes in clipboard order. Defaults to every source slide. */
	slideIndices?: readonly number[];
	/** Destination insertion point, zero based. Defaults to after its last slide. */
	insertAt?: number;
	/**
	 * Give the slides the layouts, and with them the theme, of the destination: the layout of the same
	 * name, else of the same type, else the first, of the master the slide before them uses. By
	 * default they keep their own masters.
	 */
	useDestinationTheme?: boolean;
	/** @internal Live slide ids that cannot be reused as new package paths. */
	reservedSlidePaths?: readonly string[];
}
export interface ImportSlidePackageResult {
	bytes: Uint8Array;
	/** Imported slide package paths, in the requested order. */
	slidePaths: string[];
	/** Embedded fonts the slides use that are not in the result as the source has them. */
	leftOut: FontLeftOut[];
	/** What of the whole deck, rather than of a slide, was added for them. */
	added: { tableStyles: boolean; fonts: boolean };
}

/**
 * Import slide OOXML and its complete owned dependency graph into another deck.
 * Source layouts, masters and themes receive independent paths. Destination theme,
 * slide size and existing parts remain unchanged. The input archives are immutable.
 * Slides of another size are scaled by one factor and centred, with their layouts and masters.
 * Slides of a deck in the other conformance class (Strict or Transitional) take the destination's.
 * The table styles and embedded fonts they use and the authors of their comments are merged into
 * those of the destination, whose own stay as they are; a font that cannot be is in `leftOut`.
 * Unsupported global dependencies are rejected explicitly before producing a result.
 */
export async function importSlidePackage(
	destination: ArrayBuffer | Uint8Array,
	source: ArrayBuffer | Uint8Array,
	options: ImportSlidePackageOptions = {},
): Promise<ImportSlidePackageResult> {
	if (
		options.insertAt !== undefined &&
		(!Number.isInteger(options.insertAt) || !Number.isFinite(options.insertAt))
	)
		throw new Error('Insertion point must be a finite integer');
	const [zip, sourceZip] = await Promise.all([openPptxZip(destination), openPptxZip(source)]);
	const presentationPath = 'ppt/presentation.xml';
	let sourceDoc = parseXml(await requiredXml(sourceZip, presentationPath));
	const destinationDoc = parseXml(await requiredXml(zip, presentationPath));
	const root = destinationDoc.documentElement;
	const ns = root.namespaceURI ?? '';
	if (sourceDoc.documentElement.namespaceURI !== ns) {
		// The opened source is a private copy: its parts take the conformance class of this deck.
		const { matchConformance } = await import('./match-conformance');
		await matchConformance(sourceZip, presentationPath, ns);
		sourceDoc = parseXml(await requiredXml(sourceZip, presentationPath));
	}
	const sourceRoot = sourceDoc.documentElement;
	if (sourceRoot.namespaceURI !== ns)
		throw new Error('The source is not a presentation of a known conformance class');
	const sourceSize = slideSizeOf(sourceRoot, ns),
		size = slideSizeOf(root, ns);
	const relationshipNs =
		ns === 'http://purl.oclc.org/ooxml/presentationml/main'
			? 'http://purl.oclc.org/ooxml/officeDocument/relationships'
			: 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
	const presentationRels = relationshipsPartFor(presentationPath);
	const sourceRels = parseRelationships(await requiredXml(sourceZip, presentationRels));
	const destinationRels = parseRelationships(await requiredXml(zip, presentationRels));
	const masterIds = Array.from(root.getElementsByTagNameNS(ns, 'sldMasterId')).map((entry) =>
		entry.getAttribute('id'),
	);
	for (const relationship of destinationRels.values()) {
		if (!relationship.type.endsWith('/slideMaster') || relationship.mode === 'External') continue;
		const master = parseXml(
			await requiredXml(zip, resolvePartPath(presentationPath, relationship.target)),
		);
		for (const entry of Array.from(master.getElementsByTagNameNS(ns, 'sldLayoutId')))
			masterIds.push(entry.getAttribute('id'));
	}
	const allocateMasterId = nativeIdAllocator(masterIds, 2147483648, 4294967295, 'master/layout');
	const masterParts = new Map<string, 'slideMaster' | 'notesMaster'>();
	for (const relationship of sourceRels.values()) {
		const type = relationship.type.slice(relationship.type.lastIndexOf('/') + 1);
		if ((type === 'slideMaster' || type === 'notesMaster') && relationship.mode !== 'External')
			masterParts.set(resolvePartPath(presentationPath, relationship.target), type);
	}
	const sourceSlides = elements(first(sourceRoot, 'sldIdLst', ns) ?? sourceRoot).filter(
		(node) => node.localName === 'sldId',
	);
	const indexes = options.slideIndices ?? sourceSlides.map((_, index) => index);
	if (
		indexes.some(
			(index) => !Number.isInteger(index) || index < 0 || index >= sourceSlides.length,
		) ||
		new Set(indexes).size !== indexes.length
	)
		throw new Error('Source slide indexes must be unique valid integers');
	if (!indexes.length)
		return {
			bytes: new Uint8Array(destination),
			slidePaths: [],
			leftOut: [],
			added: { tableStyles: false, fonts: false },
		};
	if ((await inspectPackageSignatures(zip)).hasSignatures)
		throw new Error(
			'Importing slides would invalidate the presentation signature. Save a copy first.',
		);
	const original = await inspectVbaPackage(zipPackageReader(zip));
	const project = new Map<string, JSZip.JSZipObject | null>();
	if (original.partName) {
		for (const name of [
			original.partName,
			relationshipsPartFor(original.partName),
			...original.relatedParts,
		])
			project.set(name, zip.file(name));
	}
	const selected = indexes.map((index) => {
		const rel = sourceRels.get(
			sourceSlides[index]!.getAttributeNS(relationshipNs, 'id') ??
				sourceSlides[index]!.getAttribute('r:id') ??
				'',
		);
		if (!rel || rel.mode === 'External') throw new Error('Source slide relationship is missing');
		return resolvePartPath(presentationPath, rel.target);
	});
	const selectedSet = new Set(selected),
		copies = new Map<string, string>();
	const existingSlides = elements(first(root, 'sldIdLst', ns) ?? root).filter(
		(node) => node.localName === 'sldId',
	);
	const insertAt = Math.min(
		Math.max(0, options.insertAt ?? existingSlides.length),
		existingSlides.length,
	);
	let standIns: ReadonlyMap<string, string> | undefined;
	if (options.useDestinationTheme) {
		const { destinationLayouts } = await import('./destination-layouts');
		const before = existingSlides[insertAt - 1];
		const neighbour = destinationRels.get(
			before?.getAttributeNS(relationshipNs, 'id') ?? before?.getAttribute('r:id') ?? '',
		);
		standIns = await destinationLayouts(
			zip,
			sourceZip,
			selected,
			neighbour && resolvePartPath(presentationPath, neighbour.target),
		);
	}
	const own = new Set(Object.keys(zip.files));
	const reserved = new Set([...own, ...(options.reservedSlidePaths ?? [])]);
	for (const path of selected) {
		let index = 1;
		while (reserved.has(`ppt/slides/slide${index}.xml`)) index++;
		const newPath = `ppt/slides/slide${index}.xml`;
		reserved.add(newPath);
		copies.set(path, newPath);
		const bytes = await sourceZip.file(path)?.async('uint8array');
		if (!bytes) throw new Error(`Source slide is missing: ${path}`);
		zip.file(newPath, bytes);
	}
	// A presentation has one notes master (CT_NotesMasterIdList): imported notes use the one here.
	const ownNotesMaster = [...destinationRels.values()].find(
		({ type, mode }) => type.endsWith('/notesMaster') && mode !== 'External',
	);
	const ownTarget = ownNotesMaster && resolvePartPath(presentationPath, ownNotesMaster.target);
	const listedNotesMaster = ownTarget && zip.file(ownTarget) ? ownTarget : undefined;
	// Also for one that the source's presentation part does not list.
	const notesMasterHere = (part: string): string | undefined =>
		[...masterParts]
			.filter(([other, type]) => type === 'notesMaster' && other !== part)
			.map(([other]) => copies.get(other))
			.find((copy) => copy !== undefined) ?? listedNotesMaster;
	const commentParts = new Map<string, string>();
	for (const path of selected) {
		await clonePartGraph({
			zip,
			sourceZip,
			copies,
			sourcePart: path,
			targetPart: copies.get(path)!,
			shouldClone: (rel, part) => {
				const type = rel.type.slice(rel.type.lastIndexOf('/') + 1);
				if (/^vba/iu.test(type) || part === presentationPath)
					throw new Error('Slide dependencies cannot include another presentation or VBA project.');
				if (type === 'slideMaster' || type === 'notesMaster') masterParts.set(part, type);
				if (type === 'comments') commentParts.set(part, rel.type);
				else if (/comment/iu.test(type))
					throw new Error(`Comments of the type ${type} are not supported`);
				if (type === 'slide' && !selectedSet.has(part))
					throw new Error('An imported slide links to a slide outside the selected set');
				return (type === 'notesMaster' && notesMasterHere(part)) || standIns?.get(part) || true;
			},
		});
	}
	const imported = new Map([...copies].filter(([, part]) => !own.has(part)));
	if (sourceSize.width !== size.width || sourceSize.height !== size.height) {
		const { rescaleSlideParts } = await import('./rescale-slide-parts');
		const textStyle = first(sourceRoot, 'defaultTextStyle', ns);
		await rescaleSlideParts(zip, [...imported.values()], sourceSize, size, textStyle);
	}
	const slideList = first(root, 'sldIdLst', ns) ?? destinationDoc.createElementNS(ns, 'p:sldIdLst');
	if (!slideList.parentNode) root.insertBefore(slideList, first(root, 'sldSz', ns) ?? null);
	const allocateSlideId = nativeIdAllocator(
		existingSlides.map((node) => node.getAttribute('id')),
		256,
		2147483647,
		'slide',
	);
	const used = new Set(destinationRels.keys());
	const register = (part: string, type: string): string => {
		const id = nextRelationshipId(used);
		used.add(id);
		destinationRels.set(id, {
			id,
			type: type.includes('/') ? type : `${relationshipNs}/${type}`,
			target: relativePartTarget(presentationPath, part),
			mode: 'Internal',
		});
		return id;
	};
	const appendEntry = (
		list: XmlElement,
		localName: string,
		relationshipId: string,
		id?: number,
	) => {
		const entry = destinationDoc.createElementNS(ns, `p:${localName}`);
		if (id !== undefined) entry.setAttribute('id', String(id));
		entry.setAttributeNS(relationshipNs, 'r:id', relationshipId);
		list.appendChild(entry);
		return entry;
	};
	const slideIds = new Map<string, string>();
	for (const [position, path] of selected.entries()) {
		const id = allocateSlideId();
		const entry = appendEntry(slideList, 'sldId', register(copies.get(path)!, 'slide'), id);
		slideList.insertBefore(entry, existingSlides[insertAt] ?? null);
		slideIds.set(sourceSlides[indexes[position]!]!.getAttribute('id') ?? '', String(id));
	}
	let masterList = first(root, 'sldMasterIdLst', ns);
	for (const [original, copied] of copies) {
		if (masterParts.get(original) !== 'slideMaster') continue;
		if (!masterList) {
			masterList = destinationDoc.createElementNS(ns, 'p:sldMasterIdLst');
			root.insertBefore(masterList, root.firstChild);
		}
		appendEntry(masterList, 'sldMasterId', register(copied, 'slideMaster'), allocateMasterId());
		const master = parseXml(await requiredXml(zip, copied));
		for (const entry of Array.from(master.getElementsByTagNameNS(ns, 'sldLayoutId')))
			entry.setAttribute('id', String(allocateMasterId()));
		zip.file(copied, buildXml(master));
	}
	let notesMasterList = first(root, 'notesMasterIdLst', ns);
	for (const [original, copied] of copies) {
		if (masterParts.get(original) !== 'notesMaster') continue;
		if (notesMasterList && first(notesMasterList, 'notesMasterId', ns)) continue;
		if (!notesMasterList) {
			notesMasterList = destinationDoc.createElementNS(ns, 'p:notesMasterIdLst');
			root.insertBefore(notesMasterList, first(root, 'handoutMasterIdLst', ns) ?? slideList);
		}
		appendEntry(notesMasterList, 'notesMasterId', register(copied, 'notesMaster'));
	}
	const deck: DeckImport = {
		zip,
		sourceZip,
		imported,
		sourceRels,
		destinationRels,
		relate: register,
	};
	if (commentParts.size > 0) {
		const { importSlideComments } = await import('./import-slide-comments');
		await importSlideComments(deck, commentParts, slideIds);
	}
	const { importTableStyles } = await import('./import-table-styles');
	const styles = await importTableStyles(deck, options.useDestinationTheme === true);
	let fonts: Awaited<
		ReturnType<(typeof import('./import-embedded-fonts'))['importEmbeddedFonts']>
	> = { added: 0, leftOut: [] };
	if (first(sourceRoot, 'embeddedFontLst', ns)) {
		const { importEmbeddedFonts } = await import('./import-embedded-fonts');
		const users = [...imported.values(), ...(styles ? [styles] : [])];
		fonts = await importEmbeddedFonts(deck, root, sourceRoot, users);
	}
	zip.file(presentationPath, buildXml(destinationDoc));
	zip.file(presentationRels, buildRelationshipsXml(destinationRels));
	requireSameMacroRelationships(original, await inspectVbaPackage(zipPackageReader(zip)));
	for (const [name, part] of project)
		if (zip.file(name) !== part)
			throw new Error('Importing slides would replace part of the destination VBA project.');
	return {
		bytes: await zip.generateAsync({ type: 'uint8array' }),
		slidePaths: selected.map((path) => copies.get(path)!),
		leftOut: fonts.leftOut,
		added: { tableStyles: styles !== undefined, fonts: fonts.added > 0 },
	};
}
/** The slide size in EMU. A deck that states none has the size PowerPoint gives it, 4:3. */
function slideSizeOf(root: XmlElement, ns: string): { width: number; height: number } {
	const size = first(root, 'sldSz', ns);
	const width = Number(size?.getAttribute('cx') ?? 9144000),
		height = Number(size?.getAttribute('cy') ?? 6858000);
	// ST_SlideSizeCoordinate: one to 56 inches.
	if ([width, height].some((side) => !(side >= 914400 && side <= 51206400)))
		throw new Error('The slide size of a presentation is not valid');
	return { width, height };
}

async function requiredXml(zip: JSZip, path: string): Promise<string> {
	const text = await zip.file(path)?.async('string');
	if (!text) throw new Error(`Required package part is missing: ${path}`);
	return text;
}

function nativeIdAllocator(
	values: readonly (string | null)[],
	min: number,
	max: number,
	kind: string,
): () => number {
	const used = new Set<number>();
	for (const value of values) {
		const id = Number(value);
		if (!Number.isInteger(id) || id < min || id > max || used.has(id))
			throw new Error(`Destination ${kind} IDs must be unique integers between ${min} and ${max}`);
		used.add(id);
	}
	let next = min;
	return () => {
		while (used.has(next) && next <= max) next++;
		if (next > max) throw new Error(`No available ${kind} IDs remain`);
		used.add(next);
		return next++;
	};
}

/**
 * Build a portable clipboard archive containing only selected slides and their dependencies.
 * `onLeftOut` gets the embedded fonts that cannot be in it.
 */
export async function createSlideClipboardPackage(
	source: ArrayBuffer | Uint8Array,
	slideIndices: readonly number[],
	onLeftOut?: (leftOut: readonly FontLeftOut[]) => void,
): Promise<Uint8Array> {
	const sourceZip = await openPptxZip(source);
	const root = parseXml(await requiredXml(sourceZip, 'ppt/presentation.xml')).documentElement;
	const size = first(root, 'sldSz', root.namespaceURI ?? '');
	const width = Number(size?.getAttribute('cx')),
		height = Number(size?.getAttribute('cy'));
	if (!width || !height) throw new Error('Source slide dimensions are missing');
	let blank: Uint8Array = new Uint8Array(await buildBlankPresentationArchive({ width, height }));
	if (root.namespaceURI === 'http://purl.oclc.org/ooxml/presentationml/main') {
		const handler = new PptxHandler();
		try {
			await handler.load(blank.buffer as ArrayBuffer);
			blank = await handler.save([], { conformance: 'strict' });
		} finally {
			handler.dispose();
		}
	}
	const { bytes, leftOut } = await importSlidePackage(blank, source, { slideIndices });
	if (leftOut.length > 0) onLeftOut?.(leftOut);
	return bytes;
}
