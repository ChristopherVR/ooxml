/**
 * Removes orphaned notes, charts (with their owned styles, colour styles, user shapes,
 * embedded workbooks and media) and dangling slide hyperlinks left behind when a slide is
 * deleted and the deck is saved. Operates only on the cloned export archive so undo history
 * in the live handler's archive stays intact.
 */
import type JSZip from 'jszip';
import { removeContentTypeOverride } from '../../../../opc/package';
import { partNameKey } from '../../../../opc/part-names';
import {
	buildRelationshipsXml,
	parseRelationships,
	relationshipsPartFor,
	resolvePartPath,
	type Relationship,
} from '../../../../opc/relationships';
import { buildXml, parseXml, type XmlElement } from '../../../../xml/index';

const PRUNABLE_SLIDE_REL = /\/(?:notesSlide|chart|chartEx)$/iu;
const PRUNABLE_SUB_REL =
	/\/(?:chartStyle|chartColorStyle|chartUserShapes|package|oleObject|image|hdphoto|audio|video|media|comments)$/iu;
const SLIDE_REL = /\/slide$/iu;
const LINKING_PART =
	/^ppt\/(?:slides|slideLayouts|slideMasters|notesSlides|handoutMasters|diagrams|drawings)\/[^/]+\.xml$/iu;

function internalTarget(owner: string, rel: Relationship): string | undefined {
	if (rel.mode !== 'Internal') return undefined;
	const target = rel.target.split('#')[0];
	return target ? resolvePartPath(owner, target) : undefined;
}

function ownerOfRels(relsPath: string): string | undefined {
	if (relsPath === '_rels/.rels') return '';
	const match = /^(?:(.*)\/)?_rels\/([^/]+)\.rels$/iu.exec(relsPath);
	if (!match) return undefined;
	return match[1] ? `${match[1]}/${match[2]}` : (match[2] ?? '');
}

function removeDanglingLinkElements(root: XmlElement, goneIds: ReadonlySet<string>): boolean {
	let changed = false;
	const all = Array.from(root.getElementsByTagName('*')) as XmlElement[];
	for (const el of all) {
		const parent = el.parentNode;
		if (!parent) continue;
		const refsGone = Array.from(el.attributes).some(
			({ namespaceURI, value }) =>
				/\/officeDocument(?:\/2006)?\/relationships$/u.test(namespaceURI ?? '') &&
				goneIds.has(value),
		);
		if (refsGone) {
			parent.removeChild(el);
			changed = true;
		}
	}
	return changed;
}

/**
 * Collects notes, chart and owned sub-parts reachable from deleted slides, keeps any part still
 * reachable from a surviving part, removes the rest, and strips dangling hyperlinks to deleted
 * slides from surviving parts.
 */
export async function pruneDeletedSlideArtifacts(
	output: JSZip,
	removed: ReadonlyMap<string, Pick<JSZip.JSZipObject, 'async'>>,
): Promise<boolean> {
	if (!removed.size) return false;

	// Case-insensitive lookup for actual entry names in `output`.
	const names = new Map<string, string>();
	for (const name of Object.keys(output.files)) {
		if (!output.files[name]?.dir) names.set(partNameKey(name), name);
	}
	const actual = (path: string): string | undefined => names.get(partNameKey(path));

	// Deleted slide keys that are no longer present in `output`.
	const deletedSlides = new Set<string>();
	for (const owner of removed.keys()) {
		if (!actual(owner)) deletedSlides.add(partNameKey(owner));
	}

	// 1. Collect candidate notes/chart parts and their owned sub-parts from deleted slides.
	const candidates = new Map<string, string>();
	const queue: string[] = [];
	const enqueue = (part: string | undefined) => {
		if (!part) return;
		const key = partNameKey(part);
		const entry = actual(part);
		if (!entry || candidates.has(key)) return;
		candidates.set(key, entry);
		queue.push(entry);
	};

	for (const [owner, entry] of removed) {
		const rels = parseRelationships(await entry.async('string'));
		for (const rel of rels.values()) {
			if (PRUNABLE_SLIDE_REL.test(rel.type)) {
				enqueue(internalTarget(owner, rel));
			}
		}
	}

	while (queue.length) {
		const part = queue.pop()!;
		const relsEntry = actual(relationshipsPartFor(part));
		if (!relsEntry) continue;
		const rels = parseRelationships(await output.file(relsEntry)?.async('string'));
		for (const rel of rels.values()) {
			if (PRUNABLE_SUB_REL.test(rel.type)) {
				enqueue(internalTarget(part, rel));
			}
		}
	}

	let modified = false;

	// 2. Keep any candidate reachable from a surviving (non-candidate) part, using BFS.
	if (candidates.size) {
		const candidateRels = new Set<string>();
		for (const part of candidates.values()) {
			candidateRels.add(partNameKey(relationshipsPartFor(part)));
		}

		const aliveQueue: string[] = [];
		const markAlive = (target: string | undefined) => {
			if (!target) return;
			const key = partNameKey(target);
			const entry = candidates.get(key);
			if (!entry) return;
			candidates.delete(key);
			aliveQueue.push(entry);
		};

		for (const relsFile of output.file(/\.rels$/iu)) {
			if (candidateRels.has(partNameKey(relsFile.name))) continue;
			const owner = ownerOfRels(relsFile.name);
			if (owner === undefined) continue;
			const rels = parseRelationships(await relsFile.async('string'));
			for (const rel of rels.values()) {
				markAlive(internalTarget(owner, rel));
			}
		}

		while (aliveQueue.length) {
			const part = aliveQueue.pop()!;
			const relsEntry = actual(relationshipsPartFor(part));
			if (!relsEntry) continue;
			const rels = parseRelationships(await output.file(relsEntry)?.async('string'));
			for (const rel of rels.values()) {
				markAlive(internalTarget(part, rel));
			}
		}

		for (const part of candidates.values()) {
			output.remove(part);
			await removeContentTypeOverride(output, part);
			const relsEntry = actual(relationshipsPartFor(part));
			if (relsEntry) output.remove(relsEntry);
			modified = true;
		}
	}

	// 3. Remove dangling slide-jump relationships and link elements pointing to deleted slides.
	if (deletedSlides.size) {
		for (const relsFile of output.file(/\.rels$/iu)) {
			const owner = ownerOfRels(relsFile.name);
			if (!owner || !LINKING_PART.test(owner)) continue;
			const rels = parseRelationships(await relsFile.async('string'));
			const goneIds = new Set<string>();
			for (const [id, rel] of rels) {
				if (!SLIDE_REL.test(rel.type)) continue;
				const target = internalTarget(owner, rel);
				if (target && deletedSlides.has(partNameKey(target))) {
					goneIds.add(id);
					rels.delete(id);
				}
			}
			if (!goneIds.size) continue;
			output.file(relsFile.name, buildRelationshipsXml(rels), { createFolders: false });
			const ownerEntry = actual(owner);
			if (ownerEntry) {
				const xml = await output.file(ownerEntry)?.async('string');
				if (xml) {
					const doc = parseXml(xml);
					if (removeDanglingLinkElements(doc.documentElement, goneIds)) {
						output.file(ownerEntry, buildXml(doc), { createFolders: false });
					}
				}
			}
			modified = true;
		}
	}

	return modified;
}
