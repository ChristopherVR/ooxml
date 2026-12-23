/**
 * DiagramML interpretation step of `computeSmartArtElementsWithoutCache`:
 * split out of `smartart-decompose.ts` to keep that file under the repo's
 * file-size budget.
 *
 * Runs the legacy family-based interpreter (`interpretSmartArtLayout`,
 * `smartart-layout-interpreter.ts`, the one every binding's live preview
 * also uses) and the per-point engine (`smartart-engine/engine-to-result.ts`,
 * which does not pick one family-level arranger for the whole diagram but
 * executes each layoutDef `layoutNode`'s own algorithm/constraints per data
 * point) in a measured priority order, trying the SECOND one only when the
 * first declines (no recognised arrangement for the whole diagram, an aux
 * `text` leaf that cannot cover every point, or an unimplemented per-point
 * algorithm - see each module's own doc comment).
 *
 * For most `layoutDefinition.uniqueId`s legacy runs first, since it is the
 * more mature interpreter overall. `ENGINE_FIRST_LAYOUT_IDS`
 * (`smartart-engine/engine-first-allowlist.ts`) lists the specific layouts
 * where `scripts/measure-smartart-engine-vs-legacy.ts` measured the engine
 * as strictly more accurate on every dataset fixture with no shape-set
 * loss (e.g. `gear1`/"Gear": legacy 76% deviation vs. engine 0.1%, because
 * the legacy composite arranger cannot reach Gear's rotated/decorative
 * named-slot children at all) - those try the engine first instead, still
 * falling back to legacy if the engine declines for a specific instance.
 * Both attempts share the same `interpretedLayoutToElements` bridge, so text
 * folding, per-run styling and id conventions are resolved identically
 * regardless of which one succeeded.
 */

import type { PptxElement, PptxSmartArtData, PptxSmartArtNode } from '../types';
import type { DrawingBounds } from './smartart-decompose-dispatch';
import { ENGINE_FIRST_LAYOUT_IDS } from '../../../diagram/engine/engine-first-allowlist';
import { runEngineLayout } from '../../../diagram/engine/engine-to-result';
import { smartArtElementTextFrame } from './smartart-element-style-label';
import { interpretedLayoutToElements } from './smartart-interpreter-drawing-bridge';
import { interpretSmartArtLayout } from './smartart-layout-interpreter';
import { flattenNodes } from '../../../diagram/layout/smartart-layout-style-helpers';
import type { SmartArtLayoutResult } from '../../../diagram/layout/smartart-layout-types';

function tryLegacy(
	smartArtData: PptxSmartArtData & {
		layoutDefinition: NonNullable<PptxSmartArtData['layoutDefinition']>;
	},
	nodes: PptxSmartArtNode[],
	containerBounds: DrawingBounds,
	palette: string[],
): SmartArtLayoutResult | undefined {
	const flat = flattenNodes(nodes);
	const style = smartArtData.style ?? 'flat';
	const interpreted = interpretSmartArtLayout({
		layoutDefinition: smartArtData.layoutDefinition,
		nodes,
		flat,
		box: { width: containerBounds.width, height: containerBounds.height },
		palette,
		style,
		elementId: 'smartart-fabrication',
		...(smartArtData.presLayoutVars !== undefined && {
			presLayoutVars: smartArtData.presLayoutVars,
		}),
		...(smartArtData.colorTransform?.roleColors !== undefined && {
			colorRoles: smartArtData.colorTransform?.roleColors,
		}),
		...(smartArtData.connections !== undefined && { connections: smartArtData.connections }),
		...(smartArtData.themeMinorFont !== undefined && { fontName: smartArtData.themeMinorFont }),
	});
	return interpreted && interpreted.nodes.length > 0 ? interpreted : undefined;
}

function tryEngine(
	smartArtData: PptxSmartArtData,
	nodes: PptxSmartArtNode[],
	containerBounds: DrawingBounds,
	palette: string[],
): SmartArtLayoutResult | undefined {
	const style = smartArtData.style ?? 'flat';
	const engineResult = runEngineLayout(smartArtData, containerBounds, nodes, palette, style);
	return engineResult && engineResult.nodes.length > 0 ? engineResult : undefined;
}

/**
 * Attempt DiagramML interpretation (legacy family interpreter and the
 * per-point engine, in the priority order `ENGINE_FIRST_LAYOUT_IDS`
 * decides) for `smartArtData`. Returns `undefined` when neither engine
 * understands the layout definition, so the caller keeps its algorithmic
 * family-approximation fallback.
 */
export function computeDiagramMlElements(
	smartArtData: PptxSmartArtData,
	nodes: PptxSmartArtNode[],
	containerBounds: DrawingBounds,
	palette: string[],
): PptxElement[] | undefined {
	const layoutDefinition = smartArtData.layoutDefinition;
	if (!layoutDefinition) {
		return undefined;
	}
	const withDef = smartArtData as PptxSmartArtData & { layoutDefinition: typeof layoutDefinition };
	const engineFirst =
		layoutDefinition.uniqueId !== undefined &&
		ENGINE_FIRST_LAYOUT_IDS.has(layoutDefinition.uniqueId);

	const first = engineFirst
		? tryEngine(smartArtData, nodes, containerBounds, palette)
		: tryLegacy(withDef, nodes, containerBounds, palette);
	const second = () =>
		engineFirst
			? tryLegacy(withDef, nodes, containerBounds, palette)
			: tryEngine(smartArtData, nodes, containerBounds, palette);
	const convert = (result: SmartArtLayoutResult | undefined): PptxElement[] | undefined =>
		result &&
		interpretedLayoutToElements(
			result,
			nodes,
			containerBounds,
			smartArtData.presLayoutVars?.bulletEnabled,
			smartArtData.connections,
		);
	const preferred = convert(first);
	const seen = preferred && readableItems(preferred, nodes, containerBounds);
	if (seen?.lost === 0) return preferred;
	// The measured order says which engine places shapes better; words left out or drawn on top of
	// each other are worse than any placement, so then the other engine gets its turn.
	const other = convert(second());
	if (!seen || !other) return preferred ?? other;
	const { labels, lost } = readableItems(other, nodes, containerBounds);
	return lost < seen.lost && labels >= seen.labels ? other : preferred;
}

/** How far (pixels) words may reach past the diagram's frame: rounding, not a lost label. */
const FRAME_SLACK = 3;
/** Below this (pixels) no letter of a label can be read. */
const MIN_LABEL = { width: 12, height: 8 };

/** Whether a label's frame lies outside the diagram's or is too thin to hold a letter. */
function isLost(label: DrawingBounds, frame: DrawingBounds): boolean {
	return (
		label.width < MIN_LABEL.width ||
		label.height < MIN_LABEL.height ||
		label.x < frame.x - FRAME_SLACK ||
		label.y < frame.y - FRAME_SLACK ||
		label.x + label.width > frame.x + frame.width + FRAME_SLACK ||
		label.y + label.height > frame.y + frame.height + FRAME_SLACK
	);
}

/**
 * How many labels `elements` has, and how many items lack their words or have them covered, cut off
 * by the frame or squeezed to a sliver.
 */
function readableItems(
	elements: PptxElement[],
	nodes: readonly PptxSmartArtNode[],
	frame: DrawingBounds,
) {
	const labels = elements.flatMap((element) => {
		const text = element.type === 'shape' ? (element.text ?? '').trim() : '';
		return text ? [{ text, box: smartArtElementTextFrame(element) ?? element }] : [];
	});
	const shown = labels.map(({ text }) => text).join('\n');
	const missing = nodes.filter(({ text }) => text.trim() && !shown.includes(text.trim())).length;
	const unreadable = labels.filter(
		({ box }, index) =>
			isLost(box, frame) ||
			labels.slice(index + 1).some(({ box: other }) => {
				const overlap =
					Math.max(
						0,
						Math.min(box.x + box.width, other.x + other.width) - Math.max(box.x, other.x),
					) *
					Math.max(
						0,
						Math.min(box.y + box.height, other.y + other.height) - Math.max(box.y, other.y),
					);
				return overlap > 0.8 * Math.min(box.width * box.height, other.width * other.height);
			}),
	).length;
	return { labels: labels.length, lost: missing + unreadable };
}
