import * as Y from 'yjs';
import { isSignaturePart } from '../../opc/signature/detection';
import {
	unchangedBranch,
	type SnapshotMergeOptions,
	type SnapshotMergeResult,
} from '../../opc/merge-snapshots';
import { SnapshotOverlaps } from '../../collab/merge-overlaps';
import { offerChoices, type MergeChoices, type MergeOverlapStep } from '../../text/merge-overlap';
import { mergeSnapshotMaps, mergeSnapshotValue, snapshotEqual } from '../../collab/merge-values';
import { composeDrawing } from './compose';
import { DrawingKeys } from './keys';
import { chooseShapeText } from './merge-text';
import { fromBase64, isLocalOnlyPart, toBase64 } from './package';
import { readSharedDrawing } from './read';
import { attrOf } from './scan';
import { pageEntry, shapeEntry, sharedDrawing } from './schema';
import { type DrawingSnapshot, readZip, snapshotDrawing } from './snapshot';
import { writeSharedDrawing } from './write';

/** The page and the shape an entry belongs to, by the names or ids that Visio shows. */
function placeOf(docs: readonly Y.Doc[], page: string, shape: string): MergeOverlapStep[] {
	const drawings = docs.map(sharedDrawing);
	const pages = drawings.map((drawing) => pageEntry(drawing.pages.get(page)));
	const shapes = drawings.map((drawing) => shapeEntry(drawing.shapes.get(`${page}/${shape}`)));
	const name = (open: string | undefined) =>
		open && (attrOf(open, 'Name') || attrOf(open, 'NameU'));
	const pageXml = pages.find((entry) => entry)?.xml;
	const open = shapes.find((entry) => entry)?.open;
	const pageName = name(pageXml?.slice(0, pageXml.indexOf('>') + 1));
	return [
		{ kind: 'page', ...(pageName ? { name: pageName } : {}) },
		{ kind: 'shape', name: name(open) || `Sheet.${(open && attrOf(open, 'ID')) ?? ''}` },
		{ kind: 'text' },
	];
}

/** Detect deletion against changes under an otherwise unchanged parent in the flat Visio maps. */
function deletionIssues(baseDoc: Y.Doc, localDoc: Y.Doc, remoteDoc: Y.Doc): string[] {
	const issues: string[] = [];
	const baseline = sharedDrawing(baseDoc);
	const content = (doc: Y.Doc, prefix: string, shape = false) => {
		const shared = sharedDrawing(doc);
		const selected = new Set([prefix]);
		if (shape)
			for (let count = -1; count !== selected.size;) {
				count = selected.size;
				const page = prefix.slice(0, prefix.indexOf('/'));
				for (const [key, raw] of shared.shapes) {
					const parent = (raw as { parent?: string }).parent;
					if (parent && selected.has(`${page}/${parent}`)) selected.add(key);
				}
			}
		const result: Record<string, unknown> = {};
		for (const [name, map] of Object.entries(shared))
			for (const [key, value] of map)
				if (
					[...selected].some((item) => key === item || key.startsWith(`${item}/`)) ||
					(shape &&
						key.startsWith(`${prefix.slice(0, prefix.indexOf('/'))}/`) &&
						[...selected].some((item) => {
							const id = item.slice(item.indexOf('/') + 1);
							const entry = value as { fk?: string; tk?: string; r?: string[] };
							return (
								(name === 'connects' && (entry.fk === id || entry.tk === id)) ||
								(name === 'cells' && entry.r?.includes(id))
							);
						}))
				)
					result[`${name}/${key}`] = value;
		return result;
	};
	for (const [leftDoc, rightDoc] of [
		[localDoc, remoteDoc],
		[remoteDoc, localDoc],
	] as const) {
		const left = sharedDrawing(leftDoc),
			right = sharedDrawing(rightDoc);
		for (const [name, baseMap, leftMap, rightMap] of [
			['page', baseline.pages, left.pages, right.pages],
			['master', baseline.masters, left.masters, right.masters],
			['shape', baseline.shapes, left.shapes, right.shapes],
		] as const)
			for (const key of baseMap.keys())
				if (
					!leftMap.has(key) &&
					rightMap.has(key) &&
					!snapshotEqual(
						content(baseDoc, name === 'master' ? `m~${key}` : key, name === 'shape'),
						content(rightDoc, name === 'master' ? `m~${key}` : key, name === 'shape'),
					)
				)
					issues.push(`A deleted Visio ${name} has concurrent changes: ${key}.`);
	}
	return issues;
}

/**
 * Combines independent saved VSDX edits through the existing page/shape/cell Yjs mapping.
 * Saved snapshots contain no operation history: overlapping XML leaves remain unresolved. When the
 * labels of shapes are all that overlaps, the result lists them; pass `choices` for all of them to
 * settle it.
 */
export function mergeDrawingSnapshots(
	base: Uint8Array,
	local: Uint8Array,
	remote: Uint8Array,
	options: SnapshotMergeOptions = {},
): Promise<SnapshotMergeResult> {
	return offerChoices((choices) => mergeOnce(base, local, remote, choices), options.choices);
}

async function mergeOnce(
	base: Uint8Array,
	local: Uint8Array,
	remote: Uint8Array,
	choices: MergeChoices | undefined,
): Promise<SnapshotMergeResult> {
	const docs: Y.Doc[] = [];
	try {
		const existing = await unchangedBranch(base, local, remote);
		if (existing) return existing;
		const seed = new Y.Doc();
		docs.push(seed);
		const seedKeys = new DrawingKeys('snapshot-base');
		seedKeys.seeding = true;
		const baseline = await snapshotDrawing(base, seedKeys);
		seed.transact(() => writeSharedDrawing(sharedDrawing(seed), baseline, seedKeys));
		const resolved = readSharedDrawing(sharedDrawing(seed));
		if (!resolved)
			return { status: 'unresolved', issues: ['The Visio baseline could not be mapped.'] };
		const branches: { doc: Y.Doc; snapshot: DrawingSnapshot }[] = [];
		for (const [index, bytes] of [local, remote].entries()) {
			const doc = new Y.Doc();
			docs.push(doc);
			Y.applyUpdate(doc, Y.encodeStateAsUpdate(seed));
			const keys = new DrawingKeys(`snapshot-${index}`);
			(await composeDrawing(resolved, base, keys)).commit();
			const snapshot = await snapshotDrawing(bytes, keys);
			doc.transact(() => writeSharedDrawing(sharedDrawing(doc), snapshot, keys));
			branches.push({ doc, snapshot });
		}
		const left = branches[0]!,
			right = branches[1]!;
		const issues = deletionIssues(seed, left.doc, right.doc);
		for (const snapshot of [baseline, left.snapshot, right.snapshot])
			if ([...snapshot.parts.keys()].some(isSignaturePart))
				issues.push('Signed drawings require explicit signature handling before merging.');
		mergeSnapshotValue(
			...([baseline, left.snapshot, right.snapshot].map((snapshot) =>
				Object.fromEntries(snapshot.media.map((media) => [media.path, media.hash])),
			) as [unknown, unknown, unknown]),
			'Visio media parts',
			issues,
		);
		const overlaps = new SnapshotOverlaps(choices);
		const merged = mergeSnapshotMaps(
			seed,
			left.doc,
			right.doc,
			[...seed.share.keys()],
			chooseShapeText(overlaps, (page, shape) => placeOf([left.doc, right.doc, seed], page, shape)),
		);
		docs.push(merged.doc);
		issues.push(...merged.issues);
		const drawing = readSharedDrawing(sharedDrawing(merged.doc));
		if (!drawing) issues.push('The merged Visio drawing could not be mapped.');
		// Window settings and thumbnails intentionally do not participate in live collaboration.
		// A saved-file merge must preserve their independent edits rather than dropping them.
		const zips = await Promise.all([base, local, remote].map((bytes) => readZip(bytes)));
		const carrier = zips[2]!;
		for (const path of new Set(
			zips.flatMap((zip) => Object.keys(zip.files)).filter(isLocalOnlyPart),
		)) {
			const values = await Promise.all(
				zips.map(async (zip) => {
					const entry = zip.file(path);
					return entry ? toBase64(await entry.async('uint8array')) : undefined;
				}),
			);
			const value = mergeSnapshotValue(values[0], values[1], values[2], path, issues);
			if (value === undefined) carrier.remove(path);
			else carrier.file(path, fromBase64(value as string));
		}
		if (issues.length || !drawing) return overlaps.unresolved(issues);
		const bytes = await carrier.generateAsync({ type: 'uint8array' });
		const result = await composeDrawing(drawing, bytes, new DrawingKeys('snapshot-result'));
		const { macroMergeIssue } = await import('../../opc/vba-merge');
		const issue = await macroMergeIssue(base, local, remote, result.bytes);
		return issue
			? { status: 'unresolved', issues: [issue] }
			: { status: 'merged', bytes: result.bytes };
	} catch {
		return {
			status: 'unresolved',
			issues: ['The VSDX snapshots could not be safely parsed or combined.'],
		};
	} finally {
		for (const doc of docs) doc.destroy();
	}
}
