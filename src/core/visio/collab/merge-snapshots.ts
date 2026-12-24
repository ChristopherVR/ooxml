import { isSignaturePart } from '../../opc/signature/detection';
import {
	unchangedBranch,
	type SnapshotMergeOptions,
	type SnapshotMergeResult,
} from '../../opc/merge-snapshots';
import {
	MAX_OVERLAPS,
	chosenSide,
	offerChoices,
	type MergeChoices,
	type MergeOverlap,
	type OverlapLevel,
} from '../../text/merge-overlap';
import type { DrawingLink } from './drawing-link';
import { DrawingKeys } from './keys';
import { forgetReroutes, layOutGlue, staleGlue } from './merge-connectors';
import { describeUnit } from './merge-describe';
import { forgetGivenNames } from './merge-given-names';
import { type KnownLink, snapshotBranches } from './merge-identity';
import { linkFrom } from './merge-links';
import { type Entries, isMaster } from './merge-model';
import type { PartStore } from './merge-parts';
import { type MergeUnit, planMerge } from './merge-plan';
import { readVersion } from './merge-read';
import type { Versions } from './merge-units';
import { DrawingWriter } from './merge-write';
import { snapshotDrawing } from './snapshot';

const LEVELS = ['fine', 'block', 'part'] as const;
const UNREADABLE = 'The VSDX snapshots could not be safely parsed or combined.';

/** What is known about where the things of the common version are in the other two. */
export interface KnownLinks {
	mine?: KnownLink;
	theirs?: KnownLink;
}
/** Where everything of the two versions is in the drawing that combines them. */
export interface CarriedLinks {
	mine: DrawingLink | undefined;
	theirs: DrawingLink | undefined;
}
export type DrawingMergeResult =
	| (Extract<SnapshotMergeResult, { status: 'merged' }> & {
			/** Missing when one version was taken as it is. */
			carried?: CarriedLinks;
	  })
	| Extract<SnapshotMergeResult, { status: 'unresolved' }>;

/**
 * Combines independent saved edits of one drawing, matched by page, shape and cell. Saved files hold
 * no operation history: where both versions changed the same thing, the result lists each place,
 * and `choices` settles them. A choice takes everything that belongs to that place from one version,
 * so that every mix of choices gives a whole drawing.
 */
export async function mergeDrawingSnapshots(
	base: Uint8Array,
	local: Uint8Array,
	remote: Uint8Array,
	options: SnapshotMergeOptions = {},
): Promise<SnapshotMergeResult> {
	const result = await combineDrawings(base, local, remote, options);
	return result.status === 'merged' ? { status: 'merged', bytes: result.bytes } : result;
}

/** `mergeDrawingSnapshots` that also tells what became of the pages and shapes of each version. */
export async function combineDrawings(
	base: Uint8Array,
	local: Uint8Array,
	remote: Uint8Array,
	options: SnapshotMergeOptions & { links?: KnownLinks } = {},
): Promise<DrawingMergeResult> {
	try {
		const existing = await unchangedBranch(base, local, remote);
		if (existing?.status === 'merged') return existing;
		const merge = await prepareMerge(base, local, remote, options.links);
		if ('status' in merge) return merge;
		return await offerChoices(
			(choices, level) => mergeOnce(merge, choices, level),
			options.choices,
			LEVELS,
		);
	} catch {
		return { status: 'unresolved', issues: [UNREADABLE] };
	}
}

/**
 * Makes the changes between two versions of a drawing again in a third one, for undo and redo after
 * others changed it. What they changed as well stays as they left it.
 */
export async function replayChanges(
	from: Uint8Array,
	to: Uint8Array,
	current: Uint8Array,
	link: DrawingLink | undefined,
): Promise<{ bytes: Uint8Array; carried: CarriedLinks }> {
	const merge = await prepareMerge(from, to, current, { mine: 'step', theirs: link ?? 'same' });
	if ('status' in merge) throw new Error(merge.issues.join(' '));
	// Taking whole shapes or pages of theirs works where single cells of both do not fit together.
	for (const level of LEVELS) {
		const { settled, units } = planMerge(merge.versions, level);
		const result = await writeMerge(
			merge,
			settled,
			units,
			units.map(() => 'theirs'),
		);
		if (result.status === 'merged') return result;
	}
	throw new Error(UNREADABLE);
}

interface Prepared {
	versions: Versions;
	store: PartStore;
	files: readonly [base: Uint8Array, mine: Uint8Array, theirs: Uint8Array];
	plans: Map<OverlapLevel, { settled: Entries; units: Described[] }>;
}
interface Described {
	unit: MergeUnit;
	overlap: MergeOverlap;
}

async function prepareMerge(
	base: Uint8Array,
	local: Uint8Array,
	remote: Uint8Array,
	links: KnownLinks = {},
): Promise<Extract<SnapshotMergeResult, { status: 'unresolved' }> | Prepared> {
	const seed = new DrawingKeys('base');
	seed.seeding = true;
	const opened = await snapshotDrawing(base, seed);
	const { mine, theirs } = await snapshotBranches(opened, local, remote, links);
	const snapshots = [opened, mine.snapshot, theirs.snapshot];
	if (snapshots.some(({ parts }) => [...parts.keys()].some(isSignaturePart)))
		return {
			status: 'unresolved',
			issues: ['Signed drawings require explicit signature handling before merging.'],
		};
	const store: PartStore = new Map();
	const first = await readVersion('base', base, opened, seed, store);
	const stored = await readVersion('theirs', remote, theirs.snapshot, theirs.keys, store, first);
	const own = await readVersion('mine', local, mine.snapshot, mine.keys, store, first, stored);
	const versions: Versions = [first, own, stored];
	const formats = versions.map(({ parts, layout }) => parts.typeOf(layout.documentPath));
	if (new Set(formats).size > 1)
		return { status: 'unresolved', issues: ['The Office file format changed during editing.'] };
	forgetGivenNames(versions);
	forgetReroutes(versions);
	return { versions, store, files: [base, local, remote], plans: new Map() };
}

async function mergeOnce(
	merge: Prepared,
	choices: MergeChoices | undefined,
	level: OverlapLevel,
): Promise<DrawingMergeResult> {
	const { versions, plans } = merge;
	let plan = plans.get(level);
	if (!plan) {
		const { settled, units } = planMerge(versions, level);
		// Too many to choose one by one: not worth describing either.
		const isTooMany = units.length > MAX_OVERLAPS;
		plan = {
			settled,
			units: units.map((unit) => ({
				unit,
				overlap: isTooMany ? undefined! : describeUnit(unit, versions),
			})),
		};
		plans.set(level, plan);
	}
	const { units } = plan;
	if (units.length > MAX_OVERLAPS)
		return {
			status: 'unresolved',
			issues: [`Concurrent changes overlap at ${units.length} places.`],
		};
	const sides = units.map(({ overlap }) => chosenSide(choices, overlap.id));
	if (sides.includes(undefined))
		return {
			status: 'unresolved',
			issues: units
				.filter((_unit, i) => !sides[i])
				.map(({ overlap }) => `Concurrent changes overlap at ${overlap.where}.`),
			overlaps: units.map(({ overlap }) => overlap),
		};
	return writeMerge(
		merge,
		plan.settled,
		units.map(({ unit }) => unit),
		sides,
	);
}

async function writeMerge(
	merge: Prepared,
	settled: Entries,
	units: readonly MergeUnit[],
	sides: readonly ('mine' | 'theirs' | undefined)[],
): Promise<
	| { status: 'merged'; bytes: Uint8Array; carried: CarriedLinks }
	| { status: 'unresolved'; issues: string[] }
> {
	const { versions, store } = merge;
	const entries: Entries = new Map(settled);
	for (const [i, unit] of units.entries()) {
		const { entries: chosen } = versions[sides[i] === 'mine' ? 1 : 2];
		for (const key of unit.keys) {
			const value = chosen.get(key);
			if (value !== undefined) entries.set(key, value);
		}
	}
	try {
		const writer = new DrawingWriter(entries, [versions[2], versions[1], versions[0]], store);
		writer.write();
		const bytes = await layOutGlue(await writer.bytes(), staleGlue(writer, versions));
		const issue = await macroIssue(
			merge,
			units.findIndex(({ elements }) => elements.includes('macros')),
			sides,
			bytes,
		);
		if (issue) return { status: 'unresolved', issues: [issue] };
		return { status: 'merged', bytes, carried: carriedBy(writer, versions) };
	} catch {
		return { status: 'unresolved', issues: [UNREADABLE] };
	}
}

function carriedBy({ ids }: DrawingWriter, [, mine, theirs]: Versions): CarriedLinks {
	const now = (node: string): string | undefined => {
		const id = ids.get(node);
		const slash = node.indexOf('/');
		if (id === undefined) return undefined;
		const kind = isMaster(node) ? 'm' : 'p';
		return slash < 0 ? `${kind}/${id}` : `${kind}/${ids.get(node.slice(0, slash))}/${id}`;
	};
	return { mine: linkFrom(mine.snapshot, now), theirs: linkFrom(theirs.snapshot, now) };
}

/**
 * SEAM: macro projects and custom ribbons. Both are one unit here (`isMacroType` in
 * `merge-read-document.ts`), and the check
 * of `opc/vba-merge.ts` has the last word. Once a version was chosen, the result has to hold
 * exactly the project and ribbon of that version, so it is checked against that version alone.
 */
async function macroIssue(
	{ files: [base, local, remote] }: Prepared,
	unit: number,
	sides: readonly ('mine' | 'theirs' | undefined)[],
	merged: Uint8Array,
): Promise<string | undefined> {
	const { macroMergeIssue } = await import('../../opc/vba-merge');
	if (unit < 0) return macroMergeIssue(base, local, remote, merged);
	const chosen = sides[unit] === 'mine' ? local : remote;
	return macroMergeIssue(chosen, chosen, chosen, merged);
}
