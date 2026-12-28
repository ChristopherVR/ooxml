import type JSZip from 'jszip';
import { exportArchive } from './export-archive';
import { pruneDeletedSlideArtifacts } from './prune-deleted-slides';
import { removeContentTypeOverride } from '../../../../opc/package';
import { partNameKey } from '../../../../opc/part-names';
import {
	buildRelationshipsXml,
	parseRelationships,
	relationshipsPartFor,
	resolvePartPath,
	type Relationship,
} from '../../../../opc/relationships';
import { elements, parseXml, type XmlElement } from '../../../../xml';
import type { PptxElement, PptxSlide, XmlObject } from '../../types';

/**
 * Per part, the relationships of the pictures, ink, sounds, videos and embedded files it named before a save of this
 * session wrote it. A clip has two, for Office 2007 and for 2010, to the same part.
 */
export type ShownPictures = Map<string, Set<string>>;

const PICTURE_RELATIONSHIP = /\/(?:image|hdphoto)$/iu;
const CAPTION_RELATIONSHIP = /\/(?:mediaCaptions|captions?|subtitles)$/iu;
const INK_RELATIONSHIP = /\/customXml$/iu;
const MEDIA_RELATIONSHIP =
	/\/(?:image|hdphoto|audio|video|media|mediaCaptions|captions?|subtitles|customXml|package|oleObject)$/iu;
const PICTURE_PART = /^ppt\/media\/[^/]+\.(?:png|jpe?g|gif|webp|bmp|tiff?|emf|wmf|svg|wdp)$/iu;
/** A clip or an embedded file can have any extension; its relationship says what it is. */
const CLIP_PART = /^ppt\/(?:media|embeddings)\/[^/]+$/iu;
/** A closed-caption track lives under `ppt/media/` or `ppt/captions/`. */
const CAPTION_PART = /^ppt\/(?:media|captions)\/[^/]+$/iu;
/** The strokes of a drawing. Any other custom XML part belongs to an add-in and stays. */
const INK_PART = /^ppt\/ink\/[^/]+\.xml$/iu;
const REFERENCES = ['embed', 'link', 'id', 'pict'] as const;

/**
 * Note the pictures and clips that `part` shows as `markup` has it, before a save writes it again: one that
 * it no longer shows afterwards was deleted here, or its insertion was undone.
 */
export function noteShownPictures(
	shown: ShownPictures,
	part: string,
	markup: string | undefined,
	relationships: readonly XmlObject[],
): void {
	if (!markup) return;
	for (const relationship of relationships) {
		const id = String(relationship['@_Id'] ?? '');
		if (!id || !MEDIA_RELATIONSHIP.test(String(relationship['@_Type'] ?? ''))) continue;
		if (!REFERENCES.some((name) => markup.includes(`:${name}="${id}"`))) continue;
		const ids = shown.get(part) ?? new Set();
		shown.set(part, ids.add(id));
	}
}

function hasEditedPicture(list: PptxElement[], depth = 0): boolean {
	return list.some((element) => {
		if (element.type === 'image' || element.type === 'picture') return element.imageDataEdited;
		return element.type === 'group' && depth < 32 && hasEditedPicture(element.children, depth + 1);
	});
}

function attributeValues(root: XmlElement): Set<string> {
	const pending = [root];
	const ids = new Set<string>();
	while (pending.length) {
		const node = pending.pop()!;
		for (const { value } of Array.from(node.attributes)) ids.add(value);
		for (const child of elements(node)) pending.push(child);
	}
	return ids;
}

function targetPart(source: string, relationship: Relationship): string | undefined {
	const target = relationship.target.split('#')[0];
	return relationship.mode === 'Internal' && target ? resolvePartPath(source, target) : undefined;
}

/** The picture, clip, caption track, ink part or embedded file a relationship of `owner` names, when it names no other part. */
function mediaPart(zip: JSZip, owner: string, relationship: Relationship): string | undefined {
	if (!MEDIA_RELATIONSHIP.test(relationship.type)) return undefined;
	const kind = PICTURE_RELATIONSHIP.test(relationship.type)
		? PICTURE_PART
		: CAPTION_RELATIONSHIP.test(relationship.type)
			? CAPTION_PART
			: INK_RELATIONSHIP.test(relationship.type)
				? INK_PART
				: CLIP_PART;
	const part = targetPart(owner, relationship);
	return part && kind.test(part) && !zip.file(relationshipsPartFor(part)) ? part : undefined;
}

/** Which pictures and clips this session can have left without a use, apart from replaced ones. */
export interface DetachedPictures {
	readonly shown: ReadonlyMap<string, ReadonlySet<string>>;
	/** The relationships of the slides that were deleted. */
	readonly removed: ReadonlyMap<string, Pick<JSZip.JSZipObject, 'async'>>;
	/** Set while the deck is shared: nothing but these parts may go (`clipParts`). */
	readonly only?: ReadonlySet<string>;
	/** Shared too: ink parts that may go once nothing shows them (`inkParts`). */
	readonly ink?: ReadonlySet<string>;
}

/**
 * Remove detached picture, ink, sound, video and embedded file parts from the export: those a slide with a replaced picture does not
 * show, and those of `detached` that nothing names any more. Keep the editor's archive and source
 * relationships intact because its undo history can still refer to the original blips.
 */
export async function archiveWithEditedPictures(
	zip: JSZip,
	slides: readonly PptxSlide[],
	detached?: DetachedPictures,
): Promise<JSZip> {
	const candidates = new Map<string, string>();
	for (const [owner, entry] of detached?.removed ?? [])
		for (const rel of parseRelationships(await entry.async('string')).values()) {
			const part = mediaPart(zip, owner, rel);
			if (part) candidates.set(partNameKey(part), part);
		}
	const only = detached?.only;
	for (const part of only ?? []) if (zip.file(part)) candidates.set(partNameKey(part), part);
	const shown = detached?.shown ?? new Map<string, ReadonlySet<string>>();
	const replacements = new Map<string, Map<string, Relationship>>();
	const edited = slides.filter((slide) => hasEditedPicture(slide.elements)).map(({ id }) => id);
	for (const owner of new Set([...edited, ...shown.keys()])) {
		const path = relationshipsPartFor(owner);
		const rels = parseRelationships(await zip.file(path)?.async('string'));
		if (!rels.size) continue;
		const markup = await zip.file(owner)?.async('string');
		if (!markup) continue;
		const before = edited.includes(owner) ? undefined : shown.get(owner);
		// Most parts that are written again still show every picture they had.
		if (before && [...before].every((id) => markup.includes(`="${id}"`))) continue;
		const values = attributeValues(parseXml(markup).documentElement);
		let changed = false;
		for (const [id, rel] of rels) {
			if (values.has(id) || (before && !before.has(id))) continue;
			const part = mediaPart(zip, owner, rel);
			if (!part || (before && only && !only.has(part) && !detached?.ink?.has(part))) continue;
			candidates.set(partNameKey(part), part);
			rels.delete(id);
			changed = true;
		}
		if (changed) replacements.set(path, rels);
	}
	if (!candidates.size && !detached?.removed?.size) return zip;
	// Every remaining relationship counts, even ones from masters or unknown part types.
	if (candidates.size) {
		for (const part of zip.file(/\.rels$/iu)) {
			const match = /^(?:(.*)\/)?_rels\/([^/]+)\.rels$/iu.exec(part.name);
			if (!match && part.name !== '_rels/.rels') continue;
			const owner = match?.[1] ? match[1] + '/' + match[2] : (match?.[2] ?? '');
			const rels = replacements.get(part.name) ?? parseRelationships(await part.async('string'));
			for (const rel of rels.values()) {
				const target = targetPart(owner, rel);
				if (target) candidates.delete(partNameKey(target));
			}
			if (!candidates.size) break;
		}
	}
	if (!candidates.size && !replacements.size && !detached?.removed?.size) return zip;
	const output = exportArchive(zip);
	for (const [path, rels] of replacements)
		output.file(path, buildRelationshipsXml(rels), { createFolders: false });
	for (const name of candidates.values()) {
		output.remove(name);
		await removeContentTypeOverride(output, name);
	}
	if (detached?.removed?.size) {
		await pruneDeletedSlideArtifacts(output, detached.removed);
	}
	return output;
}
