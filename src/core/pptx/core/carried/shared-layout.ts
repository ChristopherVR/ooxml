/**
 * The layout a slide of a shared deck is saved with.
 *
 * @module core/carried/shared-layout
 */
import type JSZip from 'jszip';

import {
	parseRelationships,
	relationshipsPartFor,
	resolvePartPath,
} from '../../../opc/relationships';
import type { PptxSlide } from '../types';

export const LAYOUT_PART = /^ppt\/slideLayouts\/[\w.-]{1,200}\.xml$/u;

export type Files = Readonly<Record<string, JSZip.JSZipObject>>;

export const plainLayoutName = (name: string | undefined): string =>
	name?.trim().toLowerCase() ?? '';

/** The name of the layout `part`, as names are compared. */
export async function layoutNameOf(files: Files, part: string): Promise<string> {
	const xml = (await files[part]?.async('string')) ?? '';
	const quoted = /<(?:\w+:)?cSld\b[^>]*?\sname=(?:"([^"]*)"|'([^']*)')/u.exec(xml);
	const name = quoted?.[1] ?? quoted?.[2];
	return plainLayoutName(
		name?.replace(/&(amp|lt|gt|quot|apos);/gu, (_whole, entity: string) => {
			const characters: Record<string, string> = {
				amp: '&',
				lt: '<',
				gt: '>',
				quot: '"',
				apos: "'",
			};
			return characters[entity]!;
		}),
	);
}

/**
 * A slide can name a layout that this file does not have and that nobody in the room has sent, and a
 * relationship to nothing makes a file PowerPoint does not open: the layout of the same name stands
 * in, else the one the slide has here, else the first.
 */
export async function layoutInFile(
	{ id, layoutPath, layoutName }: PptxSlide,
	files: Files,
	loaded: Map<string, Promise<string>> = new Map(),
): Promise<string | undefined> {
	const isHere = (part: string): boolean => LAYOUT_PART.test(part) && Object.hasOwn(files, part);
	if (!layoutPath || isHere(layoutPath)) return layoutPath;
	const all = Object.keys(files).filter(isHere);
	const wanted = plainLayoutName(layoutName);
	for (const part of wanted ? all : []) {
		const name = loaded.get(part) ?? layoutNameOf(files, part);
		loaded.set(part, name);
		if ((await name) === wanted) return part;
	}
	const relations = Object.hasOwn(files, relationshipsPartFor(id))
		? parseRelationships(await files[relationshipsPartFor(id)]!.async('string'))
		: new Map<string, never>();
	const own = [...relations.values()]
		.filter(({ type }) => type.endsWith('/slideLayout'))
		.map(({ target }) => resolvePartPath(id, target));
	return own.find(isHere) ?? all[0] ?? layoutPath;
}
