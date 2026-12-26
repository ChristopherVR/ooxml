/**
 * Overlay each node's own quick-style role colour onto the DiagramML
 * interpreter's output.
 *
 * `nodeFill` (`smartart-layout-style-helpers.ts`) cycles every rendered node
 * through ONE flat palette by rendered-order index, regardless of the node's
 * own role: an org-chart's assistant nodes (`presStyleLbl="asst1"`, etc.) get
 * the same generic cycled colour as an ordinary report instead of the "asst"
 * role's own colour list from `ppt/diagrams/colors*.xml`. This post-pass
 * corrects that, joining each rendered node back to its source
 * `DiagramNode` by {@link RenderedNode.nodeId} (every arranger sets it)
 * and swapping in the resolved role's own cycled fill colour - without
 * disturbing an EXPLICIT per-node `node.style.fillColor` override (still
 * applied earlier, inside `nodeFill`) or a node with no recognised role.
 *
 * @module smartart-node-role-colors
 */

import { labelPainter } from '../engine/label-paint';
import type { DiagramNode, DiagramRoleColorList } from '../model';
import type { RenderedNode, SmartArtLayoutResult } from './smartart-layout-types';

/** Per-styleLbl-role resolved colour lists (from a diagram colour transform). */
export type SmartArtColorRoleMap = Record<string, DiagramRoleColorList>;

/**
 * Overlay each node's own quick-style role fill colour and style-label paint
 * (`labelPainter`: unfilled `revTx` text boxes, translucent panels, backdrops)
 * onto the interpreter output. Returns `result` unchanged when no node carries
 * a matching role.
 */
export function applySmartArtRoleColors(
	result: SmartArtLayoutResult,
	flat: DiagramNode[],
	colorRoles: SmartArtColorRoleMap | undefined,
	themeLightColor?: string,
): SmartArtLayoutResult {
	const hasRoles = Boolean(colorRoles && Object.keys(colorRoles).length > 0);
	const nodeById = new Map(flat.map((node) => [node.id, node]));
	const roleOccurrence = new Map<string, number>();
	const paintLabel = labelPainter({ roles: colorRoles, light: themeLightColor });
	let changed = false;
	const nodes = result.nodes.map((node): RenderedNode => {
		const source = node.nodeId ? nodeById.get(node.nodeId) : undefined;
		const role = node.styleLabel ?? source?.styleRole;
		if (!role || source?.style?.fillColor) {
			return node;
		}
		const labelPaint = paintLabel(role, node.fill);
		if (Object.keys(labelPaint).length > 0) {
			changed = true;
			const { fontColor: labelColor, ...body } = labelPaint;
			return {
				...node,
				...body,
				...(labelColor && !source?.style?.fontColor ? { fontColor: labelColor } : {}),
				styleLabel: role,
			};
		}
		if (!hasRoles) {
			return node;
		}
		const roleFillColors = colorRoles?.[role]?.fill;
		if (!roleFillColors || roleFillColors.length === 0) {
			return node;
		}
		changed = true;
		const index = roleOccurrence.get(role) ?? 0;
		roleOccurrence.set(role, index + 1);
		return { ...node, fill: roleFillColors[index % roleFillColors.length]! };
	});
	return changed ? { ...result, nodes } : result;
}
