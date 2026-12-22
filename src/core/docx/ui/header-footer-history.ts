import type { Block, SectionProperties } from '../index';
import type { Transaction } from 'prosemirror-state';
import { sectionLayoutJson, sectionsFromLayout } from '../index';
import { idInRange, randomIdSource } from '../../opc/reproducible';
import { ListAttrStep } from './list-step';
import { parseSectionParts } from './section-part-data';

/** Sets the headers and footers. */
export class SectionPartsStep extends ListAttrStep {
	constructor(value: unknown, base?: unknown, own?: ReadonlySet<string>) {
		super('sectionParts', value, base, own);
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

/**
 * Adds the steps for what is new in the page setup, headers and footers of `sections` to `tr`. In a
 * document that is `shared`, a part they add gets a name drawn at random: counted from the parts
 * there are, two people's new parts would have one name, and so be one part.
 */
export function setSections(
	tr: Transaction,
	sections: SectionProperties[] | undefined,
	shared: boolean,
): void {
	const layout = sections ? sectionLayoutJson(sections) : null;
	if (layout !== tr.doc.attrs.sections) tr.step(new ListAttrStep('sections', layout));
	const before = String(tr.doc.attrs.sectionParts);
	const names = new Map<string, string>();
	const parts = sectionPartsJson(sections).replace(
		/("partName":"word\/(?:head|foot)er)\d+\.xml"/g,
		(name, stem) => {
			if (!shared || before.includes(name)) return name;
			if (!names.has(name))
				names.set(name, `${stem}${idInRange(randomIdSource, 1000, 2 ** 31)}.xml"`);
			return names.get(name)!;
		},
	);
	if (parts !== before) tr.step(new SectionPartsStep(parts));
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
	return sectionsFromLayout(
		layout.map(({ headers: _headers, footers: _footers, ...section }) => section),
		sources,
		blocks,
	);
}

/** Prevents an in-place editor from being torn down by its own forwarded transaction. */
export const HEADER_FOOTER_INPUT = 'header-footer-input';
