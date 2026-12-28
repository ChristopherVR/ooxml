import type { VisioOutline } from '../connector-outline';
import type { VisioMatrix, VisioShape } from '../model';
import { composeAffine } from '../../geometry/affine';
import { visioHidesMembers } from '../visibility';

/**
 * What a glued shape draws, members included, for the end of a straight connector: as
 * `edit-connector-outline-read.ts` reads it when the change is saved. `transform` is where the
 * shape lies, which during a drag is not where it is saved.
 */
export function shapeOutlines(shape: VisioShape, transform: VisioMatrix): VisioOutline[] {
	const result: VisioOutline[] = [];
	const visit = (item: VisioShape, place: VisioMatrix) => {
		if (item.hidden && visioHidesMembers(item)) return;
		// Visio looks past the connectors of a group, but not past its other lines.
		if (!item.hidden && !(item.kind === 'connector' && item.connectorRoute !== undefined)) {
			const line = item.kind === 'foreign' || item.style.linePattern !== 0,
				fill = item.kind === 'foreign' || item.style.fillPatternIndex !== 0;
			for (const { path, fill: filled, stroke } of item.geometry)
				if ((filled && fill) || (stroke && line)) result.push({ path, transform: place });
		}
		for (const member of item.children) visit(member, composeAffine(place, member.transform));
	};
	visit(shape, transform);
	return result;
}
