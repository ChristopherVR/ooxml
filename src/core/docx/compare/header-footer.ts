import type { Block, HeaderFooterContent, HeaderFooterSlots, SectionProperties } from '../model';
import type { CompareContext } from './context';
import { compareStory } from './story';
import { isAtomicRun } from './tokens';

const KINDS = ['headers', 'footers'] as const;
const SLOTS = ['default', 'first', 'even'] as const satisfies readonly (keyof HeaderFooterSlots)[];

const emptyStory = (context: CompareContext): Block[] => [
	{ type: 'paragraph', id: context.blockId(), runs: [] },
];

function plainStory(content: HeaderFooterContent): boolean {
	return content.blocks.every(
		(block) =>
			block.type === 'paragraph' &&
			(!block.style || block.style === 'Header' || block.style === 'Footer') &&
			!block.numbering &&
			!block.bookmarks?.length &&
			!block.contentControl &&
			block.runs.every((run) => !isAtomicRun(run) && !run.style && !run.commentIds?.length),
	);
}

interface StoryPair {
	original: HeaderFooterContent | undefined;
	revised: HeaderFooterContent;
	ambiguous: boolean;
	compareFromEmpty?: boolean;
}

/** Match explicit section slots; a shared revised part cannot hold conflicting changes. */
export function compareHeadersAndFooters(
	original: SectionProperties[] | undefined,
	revised: SectionProperties[] | undefined,
	context: CompareContext,
	partNames: () => ReadonlySet<string> | undefined,
	bothEven: boolean,
): { sections: SectionProperties[] | undefined; complete: boolean } {
	const before = original ?? [];
	const after = revised ?? [];
	const pairs = new Map<string, StoryPair>();
	const deleted = new Map<(typeof KINDS)[number], HeaderFooterSlots>();
	const canUseEmpty = before.length === 1 && after.length === 1;
	let occupied: Set<string> | undefined;
	const nextStoryName = (kind: (typeof KINDS)[number]) => {
		if (!occupied) {
			const names = partNames();
			if (!names) return undefined;
			occupied = new Set(names);
		}
		for (let n = 1; n <= occupied.size + 1; n++) {
			const filename = (kind === 'headers' ? 'header' : 'footer') + 'Compare' + n + '.xml';
			if (
				!occupied.has(('word/' + filename).toLowerCase()) &&
				!occupied.has(('word/_rels/' + filename + '.rels').toLowerCase())
			) {
				occupied.add(('word/' + filename).toLowerCase());
				return 'word/' + filename;
			}
		}
		return undefined;
	};
	let complete = true;
	if (before.length !== after.length) {
		const hasStories = [...before, ...after].some((section) =>
			KINDS.some((kind) => SLOTS.some((slot) => section[kind]?.[slot])),
		);
		if (hasStories)
			context.warn('Headers and footers were kept because the section counts differ.');
		return { sections: revised, complete: !hasStories };
	}
	for (const [index, section] of after.entries())
		for (const kind of KINDS)
			for (const slot of SLOTS) {
				const a = before[index]?.[kind]?.[slot];
				const b = section[kind]?.[slot];
				if (!a && !b) continue;
				// Only standalone sections can synthesize a blank story without hiding an inherited one.
				const blankAllowed =
					canUseEmpty &&
					(slot === 'default' ||
						(slot === 'first' && before[index]?.titlePage && section.titlePage) ||
						(slot === 'even' && bothEven));
				const compareFromEmpty = Boolean(blankAllowed && !a && b && plainStory(b));
				if (!b && blankAllowed && a?.partName && plainStory(a)) {
					const partName = nextStoryName(kind);
					if (partName) {
						const removed = deleted.get(kind) ?? {};
						removed[slot] = {
							partName,
							blocks: compareStory(a.blocks, emptyStory(context), context),
						};
						deleted.set(kind, removed);
						continue;
					}
				}
				if ((!a?.partName && !compareFromEmpty) || !b?.partName) complete = false;
				if (!b?.partName) continue;
				const pair = pairs.get(b.partName);
				if (pair) {
					if (
						pair.original?.partName !== a?.partName ||
						(pair.compareFromEmpty ?? false) !== compareFromEmpty
					)
						pair.ambiguous = true;
				} else
					pairs.set(b.partName, { original: a, revised: b, ambiguous: false, compareFromEmpty });
			}
	const compared = new Map<string, Block[]>();
	for (const [partName, pair] of pairs) {
		if ((!pair.original?.partName && !pair.compareFromEmpty) || pair.ambiguous) {
			complete = false;
			continue;
		}
		compared.set(
			partName,
			compareStory(pair.original?.blocks ?? emptyStory(context), pair.revised.blocks, context),
		);
	}
	if (!complete)
		context.warn(
			'Header and footer slots with added, removed or differently shared references were kept as revised.',
		);
	if (!compared.size && !deleted.size) return { sections: revised, complete };
	return {
		sections: after.map((section) => {
			const copy = { ...section };
			for (const kind of KINDS) {
				const slots = section[kind];
				const removed = deleted.get(kind);
				if (!slots && !removed) continue;
				const next = { ...slots, ...removed };
				for (const slot of SLOTS) {
					const content = next[slot];
					const blocks = content?.partName && compared.get(content.partName);
					if (content && blocks) next[slot] = { ...content, blocks };
				}
				copy[kind] = next;
			}
			return copy;
		}),
		complete,
	};
}
