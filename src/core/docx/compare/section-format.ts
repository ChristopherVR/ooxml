import type { Block, SectionProperties } from '../model';
import { priorSectionProperties, SECTION_ELEMENT_KEYS } from '../property-revisions';
import type { CombineState, CompareContext } from './context';

const KEYS = Object.values(SECTION_ELEMENT_KEYS).flat();

/** Two copies of a section, one or both with a tracked property change: one change stays. */
function combinedSection(
	before: SectionProperties,
	section: SectionProperties,
	combine: CombineState,
): SectionProperties {
	if (before === section || !before.formatRevision) return section;
	const changed = Object.keys(
		priorSectionProperties(before.formatRevision) ?? {},
	) as (keyof SectionProperties)[];
	const same = changed.every(
		(key) => JSON.stringify(before[key] ?? null) === JSON.stringify(section[key] ?? null),
	);
	if (section.formatRevision) {
		if (same) return section;
		combine.conflicts.formatting++;
		if (combine.formatting === 'revised') return section;
	}
	const result = Object.fromEntries(
		Object.entries({
			...section,
			...Object.fromEntries(changed.map((key) => [key, before[key]])),
			formatRevision: before.formatRevision,
		}).filter(([, value]) => value !== undefined),
	);
	return result as unknown as SectionProperties;
}

export function compareSections(
	original: SectionProperties[] | undefined,
	revised: SectionProperties[] | undefined,
	blocks: Block[],
	context: CompareContext,
): SectionProperties[] | undefined {
	const { combine } = context;
	if (!context.compareFormatting && !combine) return revised;
	if ((original?.length ?? 0) !== (revised?.length ?? 0)) {
		context.omitted.add('sections');
		context.warn(
			'Section properties were kept as revised because the section breaks could not be paired.',
		);
		return revised;
	}
	const available = new Set(blocks.map((block) => block.id));
	return revised?.map((section, index) => {
		const before = original?.[index];
		if (!before) return section;
		if (combine && (before.formatRevision || section.formatRevision))
			return combinedSection(before, section, combine);
		if (!context.compareFormatting) return section;
		const prior = Object.fromEntries(
			KEYS.filter(
				(key) => JSON.stringify(before[key] ?? null) !== JSON.stringify(section[key] ?? null),
			).map((key) => [key, before[key] ?? null]),
		);
		if (!Object.keys(prior).length) return section;
		if (!available.has(section.endsAtBlockId)) {
			context.omitted.add('sections');
			context.warn(
				'A section property change did not have a stable section boundary to attach to.',
			);
			return section;
		}
		return {
			...section,
			formatRevision: {
				...context.revision('sectionChange'),
				previousProperties: prior,
			},
		};
	});
}
