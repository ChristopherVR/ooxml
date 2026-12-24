// The merge of three saved versions of a Word or PowerPoint file, and which choices it offers: the
// smallest units that lead to a valid file, larger ones where those do not fit together or are too
// many, and in the end the whole file.
import {
	MAX_OVERLAPS,
	chosenSide,
	describeOverlap,
	type MergeChoices,
	type MergeOverlap,
	type MergeSide,
} from '../text/merge-overlap';
import { groupOverlaps } from '../text/merge-overlap-groups';
import { describePart, type MergeFormat } from './merge-formats';
import { MergeRun } from './merge-graph';
import { mergeMacros, withMacrosOf } from './merge-macros';
import { MergePackage, PartDigests } from './merge-package';
import { PartGraph } from './merge-refs';
import {
	unchangedBranch,
	type SnapshotMergeOptions,
	type SnapshotMergeResult,
} from './merge-snapshots';
import { MAIN_PART_RELATIONSHIPS } from './vba-part';

type Files = readonly [base: Uint8Array, mine: Uint8Array, theirs: Uint8Array];
/** A result with, while something is open, the parts whose choices do not fit together. */
type Attempt = {
	overlaps: readonly MergeOverlap[];
	issues: readonly string[];
	faulty: ReadonlySet<string>;
	bytes: () => Promise<Uint8Array>;
};

const WHOLE_FILE = '';
const allOf = (overlaps: readonly MergeOverlap[], side: MergeSide): MergeChoices =>
	Object.fromEntries(overlaps.map(({ id }) => [id, side]));

/** The main part of a version, by the package's own relationship to it. */
const mainOf = (pack: MergePackage) =>
	pack.links('').find((link) => MAIN_PART_RELATIONSHIPS.has(link.type))?.path;

export async function mergePackages(
	files: Files,
	format: MergeFormat,
	{ choices }: SnapshotMergeOptions = {},
): Promise<SnapshotMergeResult> {
	const existing = await unchangedBranch(...files);
	if (existing?.status === 'merged') return existing;
	const macros = await mergeMacros(files, choices).catch(() => ({
		issue: 'The macro relationships could not be reconciled.',
	}));
	if ('issue' in macros && macros.issue) return { status: 'unresolved', issues: [macros.issue] };
	const {
		overlap: macroOverlap,
		source,
		isOpen,
	} = macros as Exclude<typeof macros, { issue: string }>;
	try {
		const digests = new PartDigests();
		const packs = (await Promise.all(files.map((bytes) => MergePackage.open(bytes, digests)))) as [
			MergePackage,
			MergePackage,
			MergePackage,
		];
		const mains = packs.map(mainOf);
		const attempts = createAttempts(packs, mains[0], format);

		/** Runs the merge with choices for shown overlaps, some of which stand for several. */
		const attempt = (own: MergeChoices | undefined, coarse: ReadonlySet<string>) => {
			const first = attempts(own, coarse);
			if (first.overlaps.length <= MAX_OVERLAPS) return first;
			const groups = groupOverlaps(first.overlaps);
			const expanded = { ...own };
			for (const { overlap, members } of groups) {
				const side = chosenSide(own, overlap.id);
				if (side) for (const { id } of members) expanded[id] = side;
			}
			const second = attempts(expanded, coarse);
			return { ...second, overlaps: groups.map(({ overlap }) => overlap) };
		};
		const wholeFile = async (): Promise<SnapshotMergeResult> => {
			const [base, mine, theirs] = packs.map((pack, at) => {
				const main = mains[at];
				return main
					? describePart(
							pack,
							main,
							pack.digest(main, () => true),
						)
					: { text: '', properties: [] };
			});
			const overlap = describeOverlap({
				part: mains[1] ?? '',
				path: 'file',
				place: [{ kind: 'document' }],
				content: [base, mine, theirs],
				source: files.map((bytes) => digests.of(bytes)),
			});
			const side = chosenSide(choices, overlap.id);
			return side
				? { status: 'merged', bytes: Uint8Array.from(files[side === 'mine' ? 1 : 2]) }
				: {
						status: 'unresolved',
						issues: ['The changes of the two versions do not fit together.'],
						overlaps: [overlap],
					};
		};

		if (
			new Set(mains).size > 1 ||
			new Set(packs.map((pack, at) => rootOf(pack, mains[at]))).size > 1
		)
			return await wholeFile();
		// Parts whose smaller changes do not fit together are one choice each.
		const coarse = new Set<string>();
		const enlarge = (faulty: ReadonlySet<string>) => {
			let isNew = false;
			for (const part of faulty) {
				const next = coarse.has(part) ? WHOLE_FILE : part;
				isNew ||= !coarse.has(next);
				coarse.add(next);
			}
			return isNew;
		};
		while (!coarse.has(WHOLE_FILE)) {
			const result = attempt(choices, coarse);
			if (result.faulty.size) {
				if (enlarge(result.faulty)) continue;
				break;
			}
			const open = [...result.overlaps, ...(macroOverlap ? [macroOverlap] : [])];
			if (!result.issues.length && !isOpen) {
				let bytes = await result.bytes();
				const { macroMergeIssue } = await import('./vba-merge');
				if (source) bytes = await withMacrosOf(bytes, source);
				const issue = await macroMergeIssue(...files, bytes, undefined, source);
				return issue ? { status: 'unresolved', issues: [issue] } : { status: 'merged', bytes };
			}
			// Offered only where taking one version at all of them leads somewhere.
			const trials = (['mine', 'theirs'] as const).map((side) => {
				const trial = attempt(allOf(result.overlaps, side), coarse);
				return trial.issues.length ? trial.faulty : undefined;
			});
			if (trials.every((faulty) => faulty?.size)) {
				if (enlarge(new Set(trials.flatMap((faulty) => [...faulty!])))) continue;
				break;
			}
			return {
				status: 'unresolved',
				issues: [
					...result.issues,
					...(isOpen ? ['Both versions changed the macros or the custom ribbon.'] : []),
				],
				overlaps: open,
			};
		}
		return await wholeFile();
	} catch (error) {
		console.error('CAUGHT', error);
		return { status: 'unresolved', issues: ['Invalid or oversized Office package'] };
	}
}

/** The namespace of the main part: that of Strict files differs, and the two cannot be mixed. */
const rootOf = (pack: MergePackage, main: string | undefined) =>
	main && /\.xml$/u.test(main) ? pack.doc(main).documentElement.namespaceURI : undefined;

function createAttempts(
	packs: readonly [MergePackage, MergePackage, MergePackage],
	main: string | undefined,
	format: MergeFormat,
) {
	const graph = new PartGraph(packs, format);
	format.prepare?.(graph);
	graph.settle(main, () => format.annotate?.(graph));
	const known = new Map<string, Attempt>();
	return (choices: MergeChoices | undefined, coarse: ReadonlySet<string>): Attempt => {
		const key = JSON.stringify([choices ?? {}, [...coarse]]);
		const before = known.get(key);
		if (before) return before;
		const run = new MergeRun(graph, format, choices, coarse);
		run.run();
		const { overlaps, issues, faulty } = run;
		const result = { overlaps, issues, faulty, bytes: () => run.bytes() };
		known.set(key, result);
		return result;
	};
}
