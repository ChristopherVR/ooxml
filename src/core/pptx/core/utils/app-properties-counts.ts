/**
 * The `docProps/app.xml` values PowerPoint itself recomputes on every save,
 * derived the way PowerPoint derives them.
 *
 * Measured over COM (PowerPoint 16.0, `Presentations.Add` + `SaveAs`, and an
 * open / edit / `Save` of a PowerPoint-authored deck):
 *
 * - `Notes` is the number of slides that HAVE a notes page (a `notesSlide`
 *   part), whether or not it holds any text. A slide whose notes page was
 *   merely opened counts; a deck whose three notes pages are all empty
 *   records 3, not 0.
 * - A slide with no title text (no title placeholder, or an empty one) is
 *   listed in `TitlesOfParts` as "PowerPoint Presentation", not as an empty
 *   `vt:lpstr`; a break inside a title is listed as a space.
 *
 * @module app-properties-counts
 */

import type { XMLParser } from 'fast-xml-parser';
import type JSZip from 'jszip';

import type { XmlObject } from '../types';

/** The `TitlesOfParts` entry PowerPoint writes for a slide with no title text. */
export const UNTITLED_SLIDE_TITLE = 'PowerPoint Presentation';

const SLIDE_REL_TYPE_SUFFIX = '/relationships/slide';
const NOTES_SLIDE_REL_TYPE_SUFFIX = '/relationships/notesSlide';
const DIAGRAM_DATA_REL_TYPE_SUFFIX = '/relationships/diagramData';

/**
 * Map derived slide titles onto the entries PowerPoint records for them. A line or paragraph
 * break in a title is recorded as a space: a PowerPoint-saved deck lists a two-line title
 * `INS` / `TRUCTIONS` as `INS TRUCTIONS` (fixtures/e2e/absolute-path-rels.pptx).
 */
export function toAppTitleEntries(titles: string[]): string[] {
	return titles.map((title) => {
		const entry = title.replace(/\r\n|[\r\n\v]/g, ' ');
		return entry.length > 0 ? entry : UNTITLED_SLIDE_TITLE;
	});
}

interface AppRelationship {
	readonly type: string;
	readonly target: string;
}

function relationshipsOf(parsed: XmlObject): AppRelationship[] {
	const root = parsed['Relationships'] as XmlObject | undefined;
	const raw = root?.['Relationship'];
	const nodes = Array.isArray(raw) ? raw : raw && typeof raw === 'object' ? [raw] : [];
	return nodes.map((entry: XmlObject) => ({
		type: String(entry['@_Type'] ?? ''),
		target: String(entry['@_Target'] ?? ''),
	}));
}

const parsedRelsCache = new WeakMap<object, { parser: object; relationships: AppRelationship[] }>();

/** Keep the relationship fields the property writer uses, from an unaltered package part. */
export function rememberAppRelationships(entry: object, parser: object, parsed: XmlObject): void {
	parsedRelsCache.set(entry, { parser, relationships: relationshipsOf(parsed) });
}

async function readRelationships(
	zip: JSZip,
	parser: XMLParser,
	path: string,
): Promise<AppRelationship[] | undefined> {
	const file = zip.file(path);
	if (!file) {
		return undefined;
	}
	const cached = parsedRelsCache.get(file);
	if (cached?.parser === parser) {
		return cached.relationships;
	}
	const rels = relationshipsOf(parser.parse(await file.async('string')) as XmlObject);
	parsedRelsCache.set(file, { parser, relationships: rels });
	return rels;
}

/** Resolve a relationship target relative to the part directory it sits in. */
function resolveTarget(baseDir: string, target: string): string {
	if (target.startsWith('/')) {
		return target.slice(1);
	}
	const parts = baseDir.split('/').filter(Boolean);
	for (const segment of target.split('/')) {
		if (segment === '..') {
			parts.pop();
		} else if (segment !== '.' && segment.length > 0) {
			parts.push(segment);
		}
	}
	return parts.join('/');
}

/** A saved slide part with the notes page and SmartArt data parts it links to. */
export interface SlidePartEntry {
	slidePath: string;
	notesPath?: string;
	diagramDataPaths: string[];
}

/**
 * List the saved package's slides in `presentation.xml.rels` order, each with
 * the notes page and SmartArt data parts its own rels point at, so an orphaned
 * `notesSlide` part left behind by a deleted slide is never reached. Returns
 * `undefined` when the package has no presentation rels to follow.
 */
export async function listSlideParts(
	zip: JSZip,
	parser: XMLParser,
): Promise<SlidePartEntry[] | undefined> {
	const presentationRels = await readRelationships(zip, parser, 'ppt/_rels/presentation.xml.rels');
	if (!presentationRels) {
		return undefined;
	}
	const slideTargets: Array<{ slidePath: string; slideDir: string; relsPath: string }> = [];
	for (const rel of presentationRels) {
		if (!rel.type.endsWith(SLIDE_REL_TYPE_SUFFIX)) {
			continue;
		}
		const slidePath = resolveTarget('ppt', rel.target);
		const slash = slidePath.lastIndexOf('/');
		const slideDir = slidePath.slice(0, slash);
		const relsPath = `${slideDir}/_rels/${slidePath.slice(slash + 1)}.rels`;
		slideTargets.push({ slidePath, slideDir, relsPath });
	}
	const slideRelsList = await Promise.all(
		slideTargets.map((item) => readRelationships(zip, parser, item.relsPath)),
	);
	const entries: SlidePartEntry[] = new Array(slideTargets.length);
	for (let i = 0; i < slideTargets.length; i++) {
		const { slidePath, slideDir } = slideTargets[i]!;
		const slideRels = slideRelsList[i] ?? [];
		let notesPath: string | undefined;
		const diagramDataPaths: string[] = [];
		for (let j = 0; j < slideRels.length; j++) {
			const rel = slideRels[j]!;
			if (notesPath === undefined && rel.type.endsWith(NOTES_SLIDE_REL_TYPE_SUFFIX)) {
				notesPath = resolveTarget(slideDir, rel.target);
			} else if (rel.type.endsWith(DIAGRAM_DATA_REL_TYPE_SUFFIX)) {
				diagramDataPaths.push(resolveTarget(slideDir, rel.target));
			}
		}
		entries[i] = {
			slidePath,
			...(notesPath !== undefined ? { notesPath } : {}),
			diagramDataPaths,
		};
	}
	return entries;
}

/**
 * Count the saved package's slides that carry a notes page (see
 * {@link listSlideParts}). Returns `undefined` when the package has no
 * presentation rels to follow.
 */
export async function countNotesPages(zip: JSZip, parser: XMLParser): Promise<number | undefined> {
	const slides = await listSlideParts(zip, parser);
	return slides?.filter((entry) => entry.notesPath !== undefined).length;
}
