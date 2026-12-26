// Canonical modern DOCX implementation; legacy CFB codecs live in ole2.
// Writes edited header and footer content back into its own package part. Only parts whose blocks
// changed are rewritten; everything else in the package stays byte-identical.
import type { BlockCopies } from './block-copies';
import type JSZip from 'jszip';
import type {
	Block,
	DocumentModel,
	HeaderFooterSlots,
	PendingMediaPart,
	SectionProperties,
} from './model';
import {
	allocatorForPart,
	relationshipsPartFor,
	writeNewRelationships,
} from './part-relationships';
import type { DocPrIdAllocator } from './docpr-ids';
import type { RelationshipAllocator } from './relationship-allocator';
import { keepUntouchedMarkup } from './save-part-splice';
import { splitMovedRanges } from './split-moved-ranges';
import { buildXml, parseXml, type XmlDocument } from './xml';
import { applyBlocks } from './write';
import { ensureContentTypeOverride, ensureDocumentRelationship } from './zip-parts';
import {
	buildRelationshipsXml,
	documentRelationshipsPart,
	mainDocumentPart,
	parseRelationships,
	type Relationship,
} from './package-parts';
import { resolvePartTarget } from './part-relationships';
import { INK_RELATIONSHIP } from './ink';

type Kind = 'headers' | 'footers';
const KINDS: Kind[] = ['headers', 'footers'];
const WORD_NS = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
const RELATIONSHIPS = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
const PART_KINDS = {
	headers: { root: 'hdr', relation: 'header', contentType: 'header' },
	footers: { root: 'ftr', relation: 'footer', contentType: 'footer' },
} as const;

/** Header/footer blocks by part name. Throws when two references to one part disagree. */
function partContents(sections: SectionProperties[] | undefined): Map<string, Block[]> {
	const parts = new Map<string, Block[]>();
	for (const section of sections ?? [])
		for (const kind of KINDS)
			for (const content of Object.values(
				section[kind] ?? {},
			) as HeaderFooterSlots[keyof HeaderFooterSlots][]) {
				if (!content?.partName) continue;
				const existing = parts.get(content.partName);
				if (existing && JSON.stringify(existing) !== JSON.stringify(content.blocks))
					throw new Error(
						`Header/footer part ${content.partName} is shared by several sections; edit every use of it the same way.`,
					);
				parts.set(content.partName, content.blocks);
			}
	return parts;
}

/** Header/footer parts the model references that the loaded package does not contain yet. */
export function newHeaderFooterParts(
	model: DocumentModel,
	base: DocumentModel | undefined,
): Array<{ partName: string; kind: Kind }> {
	const existing = partContents(base?.sections);
	const found = new Map<string, Kind>();
	for (const section of model.sections ?? [])
		for (const kind of KINDS)
			for (const content of Object.values(section[kind] ?? {}) as Array<
				HeaderFooterSlots[keyof HeaderFooterSlots]
			>)
				if (content?.partName && !existing.has(content.partName)) found.set(content.partName, kind);
	return [...found].map(([partName, kind]) => ({ partName, kind }));
}

/**
 * `model` with a name of its own for each new header or footer part: one that no part can have, or
 * that another part of the package has, or none, is replaced by a free one, so that its text is
 * saved.
 */
export function withNewPartNames(
	model: DocumentModel,
	base: DocumentModel | undefined,
	names: Iterable<string>,
): DocumentModel {
	const taken = new Set(Array.from(names, (name) => name.toLowerCase()));
	const given = new Map<string, string>();
	for (const section of base?.sections ?? [])
		for (const kind of KINDS)
			for (const content of Object.values(section[kind] ?? {}))
				if (content?.partName) given.set(kind + content.partName, content.partName);
	let changed = false;
	const sections = model.sections?.map((section, index) => {
		const next = { ...section };
		for (const kind of KINDS)
			for (const [slot, content] of Object.entries(section[kind] ?? {})) {
				if (!content) continue;
				const { partName } = content;
				const key = kind + (partName || `${slot} ${index}`);
				let name = given.get(key) ?? partName ?? '';
				if (!given.has(key)) {
					if (!/^word\/[\w-]+\.xml$/.test(name) || taken.has(name.toLowerCase()))
						for (let n = 1; taken.has(name) || n === 1; n++)
							name = `word/${PART_KINDS[kind].relation}${n}.xml`;
					taken.add(name.toLowerCase());
					given.set(key, name);
				}
				if (name === partName) continue;
				changed = true;
				next[kind] = { ...next[kind], [slot]: { ...content, partName: name } };
			}
		return next;
	});
	return changed ? { ...model, sections: sections! } : model;
}

/**
 * A copied header's relationships, each ink part copied for it: ink edited in the copy must not
 * change the header it was copied from, which shares nothing else that is edited in place.
 */
async function withOwnInkParts(zip: JSZip, source: string, xml: string): Promise<string> {
	const rels = parseRelationships(xml);
	let changed = false;
	for (const rel of rels.values()) {
		if (rel.type !== INK_RELATIONSHIP || rel.mode === 'External') continue;
		const from = zip.file(resolvePartTarget(source, rel.target));
		if (!from) continue;
		let index = 1;
		while (zip.file(`word/ink/ink${index}.xml`)) index++;
		const part = `word/ink/ink${index}.xml`;
		zip.file(part, await from.async('uint8array'));
		await ensureContentTypeOverride(zip, part, 'application/inkml+xml');
		rel.target = part.slice('word/'.length);
		changed = true;
	}
	return changed ? buildRelationshipsXml(rels) : xml;
}

/** The relationship id of each header and footer part of the document, by part name. */
export const headerFooterRelationships = (
	relationships: ReadonlyMap<string, Relationship>,
	mainPart: string,
): Map<string, string> =>
	new Map(
		[...relationships]
			.filter(([, { type, mode }]) => mode !== 'External' && /\/(?:header|footer)$/.test(type))
			.map(([id, { target }]) => [resolvePartTarget(mainPart, target), id]),
	);

/**
 * Creates every header/footer part the model added: an empty part, its content-type override and
 * its document relationship. Returns the relationship id of each new part so `w:sectPr` can
 * reference it. The part's blocks are written afterwards by `applyHeaderFooterEdits`.
 */
export async function createHeaderFooterParts(
	zip: JSZip,
	model: DocumentModel,
	base: DocumentModel | undefined,
	docPrIds?: DocPrIdAllocator,
): Promise<Map<string, string>> {
	const ids = new Map<string, string>();
	/** The package's own headers and footers: a copy is made of nothing else. */
	const stories = headerFooterRelationships(
		parseRelationships(await zip.file(documentRelationshipsPart(zip))?.async('string')),
		mainDocumentPart(zip),
	);
	for (const { partName, kind } of newHeaderFooterParts(model, base)) {
		const info = PART_KINDS[kind];
		zip.file(
			partName,
			`<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:${info.root} xmlns:w="${WORD_NS}" xmlns:r="${RELATIONSHIPS}"/>`,
		);
		const content = (model.sections ?? [])
			.flatMap((section) => Object.values(section[kind] ?? {}))
			.find((content) => content?.partName === partName);
		const from = content?.sourcePartName;
		const source = from && stories.has(from) && zip.file(from);
		if (source) {
			const xml = await source.async('string');
			zip.file(
				partName,
				docPrIds
					? xml.replace(
							/(<(?:[\w.-]+:)?docPr\b[^>]*?\sid\s*=\s*["'])\d+(["'])/g,
							(_match: string, start: string, end: string) => `${start}${docPrIds.next()}${end}`,
						)
					: xml,
			);
			const rels = zip.file(relationshipsPartFor(from));
			if (rels)
				zip.file(
					relationshipsPartFor(partName),
					await withOwnInkParts(zip, from, await rels.async('string')),
				);
		}
		await ensureContentTypeOverride(
			zip,
			partName,
			`application/vnd.openxmlformats-officedocument.wordprocessingml.${info.contentType}+xml`,
		);
		ids.set(
			partName,
			await ensureDocumentRelationship(
				zip,
				`${RELATIONSHIPS}/${info.relation}`,
				partName.slice('word/'.length),
			),
		);
	}
	return ids;
}

/** Sections with header/footer content reduced to part references, for comparing layout only. */
export function sectionLayout(sections: SectionProperties[] | undefined): unknown {
	return (sections ?? []).map((section) => {
		const copy: Record<string, unknown> = { ...section };
		for (const kind of KINDS) {
			const slots = section[kind];
			if (slots)
				copy[kind] = Object.fromEntries(
					Object.entries(slots).map(([slot, content]) => [slot, content?.partName ?? null]),
				);
		}
		return copy;
	});
}

/**
 * Rewrites every header/footer part whose blocks differ from the loaded baseline. `preferred` is
 * the same model with contents the save would rather write (its fields brought up to date): a
 * part the writer cannot rebuild from it is written from `model`, whose errors are the save's.
 */
export async function applyHeaderFooterEdits(
	zip: JSZip,
	model: DocumentModel,
	base: DocumentModel,
	pendingMedia?: ReadonlyMap<string, PendingMediaPart>,
	docPrIds?: DocPrIdAllocator,
	preferred?: DocumentModel,
	copies?: BlockCopies,
): Promise<void> {
	const next = partContents(model.sections);
	const better = preferred && partContents(preferred.sections);
	const previous = partContents(base.sections);
	const sources = new Map(
		(model.sections ?? []).flatMap((section) =>
			KINDS.flatMap((kind) =>
				Object.values(section[kind] ?? {}).flatMap((content) =>
					content?.partName && content.sourcePartName
						? [[content.partName, content.sourcePartName] as const]
						: [],
				),
			),
		),
	);
	const contentWidthTwips = Math.round(
		(model.page.width - model.page.marginLeft - model.page.marginRight) * 15,
	);
	const created = new Set(newHeaderFooterParts(model, base).map((part) => part.partName));
	for (const [partName, blocks] of next) {
		const original =
			previous.get(partName) ??
			previous.get(sources.get(partName) ?? '') ??
			(created.has(partName) ? [] : undefined);
		if (!original) continue;
		const wanted = better?.get(partName);
		// The preferred content first; a part the writer cannot rebuild from it is written from
		// `model`, and only an error of that one is the save's.
		const choices =
			wanted && JSON.stringify(wanted) !== JSON.stringify(blocks) ? [wanted, blocks] : [blocks];
		let built: { doc: XmlDocument; allocator: RelationshipAllocator; source: string } | undefined;
		for (const [index, content] of choices.entries()) {
			if (JSON.stringify(original) === JSON.stringify(content)) break;
			const file = zip.file(partName);
			if (!file) throw new Error(`Header/footer part ${partName} is missing from the package.`);
			try {
				const source = await file.async('string');
				const doc = parseXml(source);
				const allocator = await allocatorForPart(zip, partName, doc, docPrIds);
				splitMovedRanges(doc.documentElement, original, content);
				applyBlocks(
					doc,
					doc.documentElement,
					content,
					original,
					allocator,
					contentWidthTwips,
					null,
					copies,
					model.paragraphStyles,
				);
				built = { doc, allocator, source };
				break;
			} catch (error) {
				if (index === choices.length - 1) throw error;
			}
		}
		if (!built) continue;
		zip.file(partName, keepUntouchedMarkup(built.source, buildXml(built.doc)));
		await writeNewRelationships(zip, partName, built.allocator.newRelationships, pendingMedia);
	}
}
