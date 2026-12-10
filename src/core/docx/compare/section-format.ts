import type { Block, SectionProperties } from '../model';
import { SECTION_ELEMENT_KEYS } from '../property-revisions';
import type { CompareContext } from './context';

const KEYS = Object.values(SECTION_ELEMENT_KEYS).flat();

export function compareSections(
	original: SectionProperties[] | undefined,
	revised: SectionProperties[] | undefined,
	blocks: Block[],
	context: CompareContext,
): SectionProperties[] | undefined {
	if (!context.compareFormatting) return revised;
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
