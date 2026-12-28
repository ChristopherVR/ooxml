import { EMU_PER_PIXEL } from '../../../../units';
import type { PptxElement, XmlObject } from '../../types';
import { ensureXmlChildOrCreate } from '../../utils/xml-access';
import { type GroupChildSpaceOwner, invertChildIntoGroupSpace } from './group-xfrm-preservation';

/**
 * A group's members are stored in its child space, not in the pixels the model has them in: restate
 * the `p14:xfrm` of ink in a group there. A group without a child space of its own keeps them.
 */
export function placeContentPartInGroup(
	part: XmlObject,
	el: PptxElement,
	space: GroupChildSpaceOwner | undefined,
): void {
	const placed = space && invertChildIntoGroupSpace(el, space, EMU_PER_PIXEL);
	if (!placed) return;
	const transform = ensureXmlChildOrCreate(
		part,
		Object.hasOwn(part, 'p:xfrm') ? 'p:xfrm' : 'p14:xfrm',
	);
	transform['a:off'] = { '@_x': String(placed.xEmu), '@_y': String(placed.yEmu) };
	transform['a:ext'] = { '@_cx': String(placed.widthEmu), '@_cy': String(placed.heightEmu) };
}
