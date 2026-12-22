/**
 * An edit of the Slide Master view as an undo step.
 *
 * Every binding records its slide masters with each step. The masters are immutable values, so a
 * record is a reference. Undo and Redo put back only what the view's canvas edits, the shapes and
 * the background of each master and layout: which parts exist, their names and their theme parts
 * belong to the package, and a step must not bring back a layout that was deleted since.
 *
 * @module pptx/editor/render/master-history
 */
import type { PptxElement, PptxSlideLayout, PptxSlideMaster } from '../../index';

type MasterPart = PptxSlideMaster | PptxSlideLayout;

const EDITED = [
	'elements',
	'backgroundColor',
	'backgroundImage',
	'backgroundImageProperties',
] as const;

/** What saving refreshes in place, and the picture addresses of one load, are no edits. */
function content(key: string, value: unknown): unknown {
	if (key === 'rawXml' || key === 'shapeId') return undefined;
	return typeof value === 'string' && value.startsWith('blob:') ? undefined : value;
}

function samePart(a: MasterPart, b: MasterPart): boolean {
	return EDITED.every(
		(key) =>
			a[key] === b[key] || JSON.stringify(a[key], content) === JSON.stringify(b[key], content),
	);
}

function byPath<T extends MasterPart>(parts: readonly T[] | undefined): Map<string, T> {
	return new Map(parts?.map((part) => [part.path, part]));
}

/** Whether the canvas content of a master or layout that both lists hold differs. */
export function slideMastersEdited(
	before: readonly PptxSlideMaster[] | undefined,
	after: readonly PptxSlideMaster[] | undefined,
): boolean {
	if (!before || !after || before === after) return false;
	const known = byPath(before);
	return after.some((master) => {
		const previous = known.get(master.path);
		if (!previous || previous === master) return false;
		if (!samePart(previous, master)) return true;
		const layouts = byPath(previous.layouts);
		return (master.layouts ?? []).some((layout) => {
			const old = layouts.get(layout.path);
			return old !== undefined && old !== layout && !samePart(old, layout);
		});
	});
}

function withPart<T extends MasterPart>(part: T, recorded: T | undefined): T {
	if (!recorded || EDITED.every((key) => part[key] === recorded[key])) return part;
	const {
		elements: _elements,
		backgroundColor: _color,
		backgroundImage: _image,
		backgroundImageProperties: _properties,
		...rest
	} = part;
	const restored: { elements?: PptxElement[] } & Partial<MasterPart> = {};
	for (const key of EDITED) {
		if (recorded[key] !== undefined) Object.assign(restored, { [key]: recorded[key] });
	}
	return { ...rest, ...restored } as T;
}

/** `current` with the shapes and backgrounds that `recorded` holds; the same array when equal. */
export function restoreSlideMasters(
	current: PptxSlideMaster[],
	recorded: readonly PptxSlideMaster[] | undefined,
): PptxSlideMaster[] {
	const known = byPath(recorded);
	const next = current.map((master) => {
		const old = known.get(master.path);
		if (!old || old === master) return master;
		const oldLayouts = byPath(old.layouts);
		const layouts = master.layouts?.map((layout) => withPart(layout, oldLayouts.get(layout.path)));
		const restored = withPart(master, old);
		return layouts?.some((layout, index) => layout !== master.layouts?.[index])
			? { ...restored, layouts }
			: restored;
	});
	return next.some((master, index) => master !== current[index]) ? next : current;
}
