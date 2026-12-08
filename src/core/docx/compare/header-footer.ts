import type { Block, HeaderFooterContent, HeaderFooterSlots, SectionProperties } from '../model';
import type { CompareContext } from './context';
import { compareStory } from './story';

const KINDS = ['headers', 'footers'] as const;
const SLOTS = ['default', 'first', 'even'] as const satisfies readonly (keyof HeaderFooterSlots)[];

interface StoryPair {
	original: HeaderFooterContent | undefined;
	revised: HeaderFooterContent;
	ambiguous: boolean;
}

/** Match explicit section slots; a shared revised part cannot hold conflicting changes. */
export function compareHeadersAndFooters(
	original: SectionProperties[] | undefined,
	revised: SectionProperties[] | undefined,
	context: CompareContext,
): { sections: SectionProperties[] | undefined; complete: boolean } {
	const before = original ?? [];
	const after = revised ?? [];
	const pairs = new Map<string, StoryPair>();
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
				if (!a?.partName || !b?.partName) complete = false;
				if (!b?.partName) continue;
				const pair = pairs.get(b.partName);
				if (pair) {
					if (pair.original?.partName !== a?.partName) pair.ambiguous = true;
				} else pairs.set(b.partName, { original: a, revised: b, ambiguous: false });
			}
	const compared = new Map<string, Block[]>();
	for (const [partName, pair] of pairs) {
		if (!pair.original?.partName || pair.ambiguous) {
			complete = false;
			continue;
		}
		compared.set(partName, compareStory(pair.original.blocks, pair.revised.blocks, context));
	}
	if (!complete)
		context.warn(
			'Header and footer slots with added, removed or differently shared references were kept as revised.',
		);
	if (!compared.size) return { sections: revised, complete };
	return {
		sections: after.map((section) => {
			const copy = { ...section };
			for (const kind of KINDS) {
				const slots = section[kind];
				if (!slots) continue;
				const next = { ...slots };
				for (const slot of SLOTS) {
					const content = slots[slot];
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
