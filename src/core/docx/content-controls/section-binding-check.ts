// Whether the items of a repeating section bound to custom XML can be added and deleted: saving
// then adds and removes the nodes they show (`section-binding.ts`), which needs a path it can
// follow, control ids to tell the items by, and nothing else showing the same nodes.
import { bindingOf } from '../binding-path';
import { nodeWithin, sectionPath } from '../section-path';
import type { ContentControl } from '../content-control-model';
import { mapBlockLists } from '../mail-merge/stories';
import type { DocumentModel } from '../model';
import { forEachControl } from './controls';
import type { ItemPlace } from './section-place';
import { controlProperties } from '../content-control';

/** A control read without `w:id` has a generated id, which is not written. */
const hasOwnId = (id: string) => /^-?\d+$/.test(id);

const bindingOfControl = (control: ContentControl) =>
	control.sourceXml?.includes('dataBinding') ? bindingOf(controlProperties(control)) : undefined;

export interface SectionBindingState {
	bound: boolean;
	supported: boolean;
	/** Whether a control shows the item's own node, so it is empty in a new item. */
	ofItem(control: ContentControl): boolean;
}

/** `body`: the section is in the body, the one story whose bound controls are written to their data. */
export function sectionBindingState(
	place: ItemPlace,
	model: DocumentModel,
	body: boolean,
): SectionBindingState {
	const binding = bindingOfControl(place.section);
	const bound = (control: ContentControl) => bindingOfControl(control);
	if (!binding)
		return { bound: false, supported: true, ofItem: (control) => bound(control) === undefined };
	const path = sectionPath(binding);
	const within = (control: ContentControl) => {
		const other = bound(control);
		return other && path && nodeWithin(binding, path, other);
	};
	const inSection = new Set<string>([place.section.id]);
	let supported =
		body &&
		path !== undefined &&
		hasOwnId(place.section.id) &&
		place.items.every(hasOwnId) &&
		!place.around.some((control) => within(control) !== undefined);
	for (const [index, chain] of place.level.chains.entries()) {
		if (!chain.some((control) => control.id === place.section.id)) continue;
		forEachControl([place.level.units[index]!], (control) => {
			if (place.around.some((outer) => outer.id === control.id)) return;
			inSection.add(control.id);
			if (control.id === place.section.id) return;
			if (within(control) === 'unknown') supported = false;
			// The nodes of a bound section inside the item repeat too.
			if (control.kind === 'repeatingSection' && bound(control)) supported = false;
		});
	}
	mapBlockLists(model, (blocks) => {
		forEachControl(blocks, (control) => {
			if (!inSection.has(control.id) && within(control) !== undefined) supported = false;
		});
		return blocks;
	});
	return {
		bound: true,
		supported,
		ofItem: (control) => bound(control) === undefined || within(control) !== undefined,
	};
}
