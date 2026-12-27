/**
 * The sounds of a slide itself, which its transition and its animations play. No element names them,
 * so in a shared deck they are completed apart (`complete.ts` does it for elements).
 *
 * @module core/carried/slide-sounds
 */
import type JSZip from 'jszip';
import { allocatePartName, relativePartTarget } from '../../../opc/clone-part-graph';
import { ensureContentTypeOverride } from '../../../opc/package';
import {
	buildRelationshipsXml,
	parseRelationships,
	relationshipsPartFor,
	resolvePartPath,
} from '../../../opc/relationships';
import type { PptxSlide, XmlObject } from '../types';
import { deepCloneData } from '../utils/clone-utils';
import { newPicturePart } from '../utils/new-picture-parts';
import { extensionOf, partKind, plainType } from './part-kinds';
import type { OwnSource } from './shared-parts';
import type { PartManifest } from './part-manifest';

const EMBED = '@_r:embed';
const AUDIO = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/audio';

/** A sound by the id the slide has for it; `undefined` when nobody has it. */
export type SlideSounds = ReadonlyMap<string, SlideSound | undefined>;
export interface SlideSound {
	readonly name: string;
	readonly bytes: Uint8Array;
}

/** Call `visit` for every node below `value` that embeds a part. */
function eachEmbed(value: unknown, visit: (node: XmlObject, id: string) => void): void {
	if (typeof value !== 'object' || value === null) return;
	const id = (value as XmlObject)[EMBED];
	if (typeof id === 'string') visit(value as XmlObject, id);
	for (const child of Object.values(value)) eachEmbed(child, visit);
}

export function slideSoundIds({ rawTiming, transition }: PptxSlide): Set<string> {
	const ids = new Set<string>();
	if (typeof transition?.soundRId === 'string') ids.add(transition.soundRId);
	eachEmbed(rawTiming, (_node, id) => ids.add(id));
	return ids;
}

/** The slide part whose ids `slide` uses: a copy keeps those of the slide it was made from. */
export const soundSourceOf = ({ id, sourceSlideId }: PptxSlide): string => sourceSlideId ?? id;

/** The sounds of `slide` that the file of this page does not have, by id. */
export function foreignSounds(
	slide: PptxSlide,
	room: PartManifest | undefined,
	own: OwnSource | undefined,
): Map<string, { digest: string | undefined; name: string | undefined }> {
	const foreign = new Map<string, { digest: string | undefined; name: string | undefined }>();
	for (const id of slideSoundIds(slide)) {
		const part = room?.parts.get(id);
		const isOwn = part
			? own?.manifest.parts.get(id)?.digest === part.digest
			: own?.relationships.has(id);
		if (!isOwn) foreign.set(id, { digest: part?.digest, name: part?.names[0] });
	}
	return foreign;
}

/** Take the nodes that play a sound of `lost` out of `node`; whether nothing is left of it. */
function removeSounds(node: XmlObject, lost: ReadonlySet<string>): boolean {
	let removed = false;
	for (const [key, value] of Object.entries(node)) {
		const list = (Array.isArray(value) ? value : [value]) as unknown[];
		const kept = list.filter((entry) => {
			if (typeof entry !== 'object' || entry === null) return true;
			if (key.endsWith(':audio')) {
				let plays = false;
				eachEmbed(entry, (_node, id) => (plays ||= lost.has(id)));
				return !plays;
			}
			return !removeSounds(entry as XmlObject, lost);
		});
		if (kept.length === list.length) continue;
		removed = true;
		if (kept.length === 0) delete node[key];
		else node[key] = (kept.length === 1 ? kept[0] : kept) as XmlObject[string];
	}
	return removed && Object.keys(node).every((key) => key.startsWith('@_'));
}

/**
 * Put `sounds` into the package, for `slide`, a private copy that has its part by now. Returns whether
 * one had to be left out.
 */
export async function placeSlideSounds(
	zip: JSZip,
	slide: PptxSlide,
	sounds: SlideSounds,
): Promise<boolean> {
	const relsPart = relationshipsPartFor(slide.id);
	const relationships = parseRelationships((await zip.file(relsPart)?.async('string')) ?? '');
	const placed = new Map<string, { id: string; part: string }>();
	const lost = new Set<string>();
	for (const [id, sound] of sounds) {
		const extension = extensionOf(sound?.name ?? '');
		const type = partKind(AUDIO, `a.${extension}`)?.types[extension];
		if (!sound || !type) {
			lost.add(id);
			continue;
		}
		const part = newPicturePart(zip, sound.bytes, extension, () =>
			allocatePartName(new Set(Object.keys(zip.files)), `ppt/media/audio1.${extension}`),
		);
		await ensureContentTypeOverride(zip, part, type);
		const known = [...relationships.values()].find(
			(entry) =>
				plainType(entry.type) === AUDIO &&
				entry.mode !== 'External' &&
				resolvePartPath(slide.id, entry.target) === part,
		);
		let next = known?.id;
		for (let n = 1; next === undefined; n += 1) if (!relationships.has(`rId${n}`)) next = `rId${n}`;
		if (!known)
			relationships.set(next, {
				id: next,
				type: AUDIO,
				mode: 'Internal',
				target: relativePartTarget(slide.id, part),
			});
		placed.set(id, { id: next, part });
	}
	if (placed.size > 0) zip.file(relsPart, buildRelationshipsXml(relationships));

	const point = (holder: { soundRId?: string | undefined; soundPath?: string | undefined }) => {
		const { soundRId: id } = holder;
		const now = id === undefined ? undefined : placed.get(id);
		if (now) Object.assign(holder, { soundRId: now.id, soundPath: now.part });
		else if (id !== undefined && lost.has(id)) {
			delete holder.soundRId;
			delete holder.soundPath;
		}
	};
	// The model of the room keeps its ids.
	for (const key of ['transition', 'animations', 'nativeAnimations', 'rawTiming'] as const)
		if (slide[key]) Object.assign(slide, { [key]: deepCloneData(slide[key]) });
	if (slide.transition) {
		point(slide.transition);
		if (!slide.transition.soundRId && lost.size > 0) delete slide.transition.rawSoundAction;
	}
	for (const effect of [...(slide.animations ?? []), ...(slide.nativeAnimations ?? [])])
		point(effect);
	if (slide.rawTiming) {
		removeSounds(slide.rawTiming, lost);
		eachEmbed(slide.rawTiming, (node, id) => {
			const now = placed.get(id);
			if (now) node[EMBED] = now.id;
		});
	}
	return lost.size > 0;
}
