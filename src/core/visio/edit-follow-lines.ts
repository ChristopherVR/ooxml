import { connectRows } from './edit-connector';
import { refuse, type ChangedCells, type Unit } from './edit-follow-page';
import { internalConnectors } from './edit-instance-connectors';
import { followConnectors } from './edit-instance-geometry';
import { registerStencilShape } from './edit-stencil-connector';
import { attribute } from './sheet';

/**
 * Lays out the lines glued to a shape that followed an edit by formula. `moved` are the shapes of it,
 * the top one or its parts, whose place, size or outline changed. Returns the changed pages.
 */
export function followLines(
	roots: ReadonlyMap<string, Element>,
	pageId: string,
	{ id, scope }: Unit,
	moved: ReadonlySet<string>,
	changed: ChangedCells,
	check: () => void,
): string[] {
	const root = roots.get(pageId)!;
	// A line finds the connection points of a part in the master, unless the page has them.
	if (scope.root.instance.hasAttribute('Master'))
		for (const { instance, template } of scope.sheets.slice(1))
			registerStencilShape(instance, template);
	for (const row of connectRows(root)) {
		const line = attribute(row, 'FromSheet') ?? '';
		if (line !== id && moved.has(line))
			refuse(
				'A glued line in a stencil shape follows this cell; it cannot be laid out again here.',
			);
	}
	if (!moved.has(id))
		return [...moved].flatMap((part) => followConnectors(roots, pageId, part, check));
	// Lines glued inside the shape go with it, unless its size or what they are glued to has changed.
	const { ids, ends } = internalConnectors(root, scope);
	const sized = ['width', 'height'].some((name) => changed.get(id)?.has(name));
	const apart = ends.some(({ target }) => moved.has(attribute(target.instance, 'ID') ?? ''));
	return followConnectors(roots, pageId, id, check, sized || apart ? undefined : ids);
}
