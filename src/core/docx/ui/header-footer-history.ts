import type { Block, SectionProperties } from '../index';
import { sectionLayoutJson, sectionsFromLayout } from '../index';
import { StepMap } from 'prosemirror-transform';
import { ListAttrStep } from './list-step';
import { parseSectionParts } from './section-part-data';

/** Identity mapping at the document boundary lets history group consecutive part-content edits. */
export class SectionPartsStep extends ListAttrStep {
	constructor(value: unknown, base?: unknown, own?: ReadonlySet<string>) {
		super('sectionParts', value, base, own);
	}
	protected override create(
		value: unknown,
		base?: unknown,
		own?: ReadonlySet<string>,
	): SectionPartsStep {
		return new SectionPartsStep(value, base, own);
	}
	override getMap(): StepMap {
		return new StepMap([0, 0, 0]);
	}
}

/** Content snapshots live separately from layout so either can enter the same document history. */
export function sectionPartsJson(sections: SectionProperties[] | undefined): string {
	return JSON.stringify(
		(sections ?? []).map(({ endsAtBlockId, headers, footers }) => ({
			endsAtBlockId,
			...(headers ? { headers } : {}),
			...(footers ? { footers } : {}),
		})),
	);
}
export function restoreSectionParts(
	layout: SectionProperties[],
	json: string,
	blocks: Block[],
): SectionProperties[] {
	const parts = parseSectionParts(json) ?? [];
	const base = layout.at(-1);
	if (!base) return layout;
	const sources = parts.map((part, i) => {
		const { headers: _headers, footers: _footers, ...geometry } = layout[i] ?? base;
		return { ...geometry, ...part };
	});
	return sectionsFromLayout(sectionLayoutJson(layout), sources, blocks);
}

/** Prevents an in-place editor from being torn down by its own forwarded transaction. */
export const HEADER_FOOTER_INPUT = 'header-footer-input';
