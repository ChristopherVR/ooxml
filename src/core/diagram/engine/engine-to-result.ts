/**
 * Bridge from the per-point layout engine (`engine.ts`) to the same
 * `SmartArtLayoutResult` shape the legacy family-based interpreter produces
 * (`smartart-layout-types.ts`), so the existing save-pipeline bridge
 * (`smartart-interpreter-drawing-bridge.ts`'s `interpretedLayoutToElements`)
 * converts either one to `PptxElement[]` identically: text projection
 * (folding, per-run styling), node-style overrides and id conventions are
 * resolved there, once, for both engines.
 *
 * Every rendered node is emitted as a `RenderedRectNode`: the ACTUAL preset
 * geometry (chevron, ellipse, hexagon, ...) is carried verbatim in
 * `presetOverride` and rendered later by the full 187-preset geometry engine
 * from a plain bounding box, so a rect-shaped carrier is sufficient
 * regardless of the visual shape - see that bridge's `rect` branch, which
 * already treats `presetOverride` as authoritative over its own `kind`
 * default.
 *
 * Declines (`undefined`) whenever the layout definition uses an algorithm
 * this engine does not implement (none in the gallery corpus today): the
 * registry (`registry.ts`) silently substitutes
 * `composite` for an unknown type so the layout still runs to completion,
 * which would otherwise produce plausible-looking but wrong geometry with no
 * signal to the caller. Checking the resolved tree's actual algorithm set
 * (not the layout definition's declared choose/if branches) also correctly
 * accepts a layout that DECLARES a `dgm:choose` naming an unsupported
 * algorithm on a branch the data never takes.
 */

import type { DiagramData, DiagramNode } from '../model';
import type { DiagramStyleIntensity } from '../types';
import { resolveFontTable } from '../layout/smartart-font-table';
import {
	colour,
	nodeFill,
	nodeOpacity,
	strokeFor,
	styleShadow,
	styleStroke,
} from '../layout/smartart-layout-style-helpers';
import type { RenderedRectNode, SmartArtLayoutResult } from '../layout/smartart-layout-types';
import { isAssistantItem } from './alg-hier';
import { connectorLines } from './connector-lines';
import { buildConnectorNode } from './connector-shape';
import { runSmartArtEngine } from './engine';
import type { EngineLayoutContext } from './engine-context';
import { applyEngineFonts } from './engine-fonts';
import type { RenderedEngineNode } from './engine-fonts';
import type { EngineNode } from './engine-node';
import { inDrawingOrder, type DrawnNode } from './drawing-order';
import { computeMoveWithMerge, sourceIdsOf } from './move-with-merge';
import { labelPainter, type LabelPainter } from './label-paint';
import { nodeTextFor } from './node-text';
import { isRenderable, transitionLabelOf } from './render-filter';
import { presetAdjustments } from './shape-adjust';
import { shapeTransform } from './shape-transform';
import { engineStyleLabel } from './style-label';
import { foldTextCarriers } from './text-carrier';
import { textMetricsFor } from './text-measure';

/** `dgm:alg/@type` values this engine executes (`registry.ts`). */
const SUPPORTED_ALGS = new Set([
	'composite',
	'lin',
	'conn',
	'snake',
	'cycle',
	'pyra',
	'hierRoot',
	'hierChild',
	'sp',
	'tx',
]);

/** 1 CSS pixel (96 dpi, this codebase's convention) in DrawingML points. */
const PT_PER_PX = 72 / 96;
const PX_PER_PT = 1 / PT_PER_PX;

/** True when every node in the resolved tree used a supported algorithm. */
function isFullySupported(root: EngineNode): boolean {
	let ok = true;
	const visit = (node: EngineNode): void => {
		if (!SUPPORTED_ALGS.has(node.alg.type) || isAssistantItem(node)) {
			ok = false;
		}
		node.children.forEach(visit);
	};
	visit(root);
	return ok;
}

function buildRenderedNode(
	node: EngineNode,
	index: number,
	nodeById: Map<string, DiagramNode>,
	palette: string[],
	style: DiagramStyleIntensity,
	paintLabel: LabelPainter,
	mergedSourceIds?: string[],
): RenderedRectNode | undefined {
	const transform = shapeTransform(node);
	if (!transform) {
		return undefined;
	}
	const sourceIds = sourceIdsOf(node);
	const primary = sourceIds.length > 0 ? nodeById.get(sourceIds[0]!) : undefined;
	const literalText = sourceIds.length === 0 ? transitionLabelOf(node) : undefined;
	// Any presented point with text makes a borderless box worth drawing, not
	// just the first: "Small Dots Vertical"'s `descText` under Node Two
	// presents an empty placeholder point before Node Three.
	const presented = sourceIds.map((id) => nodeById.get(id));
	if (!isRenderable(node, presented, literalText)) {
		return undefined;
	}
	const hidden = Boolean(node.shape?.hideGeom);
	const text = primary?.text ?? literalText ?? '';
	const sw = hidden ? 0 : styleStroke(style);
	const x = transform.x * PX_PER_PT;
	const y = transform.y * PX_PER_PT;
	const width = transform.w * PX_PER_PT;
	const height = transform.h * PX_PER_PT;
	const styleLabel = engineStyleLabel(node);
	// A colour given to the item itself wins over its style label's.
	const paint =
		hidden || primary?.style?.fillColor ? {} : paintLabel(styleLabel, colour(index, palette));
	const { fontColor: labelColor, ...body } = paint;
	const foldedNodeIds = [
		...sourceIds.slice(1),
		...(mergedSourceIds ?? []).filter((id) => !sourceIds.includes(id)),
	];
	return {
		kind: 'rect',
		key: `${node.name || 'engine-node'}-${index}`,
		x,
		y,
		width,
		height,
		rx: 0,
		fill: hidden ? 'none' : primary ? nodeFill(primary, index, palette) : colour(index, palette),
		stroke: hidden ? 'none' : strokeFor(sw),
		strokeWidth: sw,
		opacity: hidden ? 1 : nodeOpacity(index, index + 1, style),
		...body,
		...(labelColor && !primary?.style?.fontColor ? { fontColor: labelColor } : {}),
		text,
		// Placeholder: `applyEngineFonts` resolves every node's size jointly
		// (equality groups span nodes) once the whole list is collected.
		fontSize: 0,
		textX: x + width / 2,
		textY: y + height / 2,
		// Picture roles often omit presOf: they present the current point's image, not its text.
		nodeId: primary?.id ?? (node.shape?.blipPhldr ? node.point.source?.id : undefined),
		picturePlaceholder: node.shape?.blipPhldr,
		layoutRole: node.name,
		presents: { pointId: node.point.id, role: node.name },
		contextNodeId: node.point.source?.id,
		textAlign: ['l', 'ctr', 'r'].includes(node.alg.params.parTxLTRAlign ?? '')
			? (node.alg.params.parTxLTRAlign as 'l' | 'ctr' | 'r')
			: undefined,
		textVerticalAnchor: ['t', 'ctr', 'b'].includes(node.alg.params.txAnchorVert ?? '')
			? (node.alg.params.txAnchorVert as 't' | 'ctr' | 'b')
			: undefined,
		rotation: transform.rotation === 0 ? undefined : transform.rotation,
		presetOverride: node.shape?.type ?? 'roundRect',
		shapeAdjustments: node.shape?.type
			? presetAdjustments(node.shape.type, node.shape.adj)
			: undefined,
		foldedNodeIds: foldedNodeIds.length > 0 ? foldedNodeIds : undefined,
		literalText,
		styleLabel,
	};
}

/**
 * Every node the engine gives its own visible shape, in document order.
 * `conn`-alg nodes are skipped: a connector's own `arrange` (`layoutTree`'s
 * dedicated final routing pass, `alg-connector.ts`) produces a real box only
 * for its supported "2-D, straight" case, leaving a degenerate zero-size box
 * for a `connRout="bend"` routing (real "Hierarchy"'s own manager-to-report
 * lines) - since `SmartArtLayoutResult.connectors` is separately, and always,
 * discarded downstream (`smartart-interpreter-drawing-bridge.ts`'s own doc
 * comment: PowerPoint reconstructs `dsp:cxn` connector shapes itself from the
 * data-model connections, so this bridge never converts connector geometry),
 * a connector was never meant to reach this rect-shape collector at all; one
 * that does previously failed `isFiniteGeometry` below and declined the
 * WHOLE diagram over a shape nothing downstream would have used anyway.
 */
function collectRenderedNodes(
	root: EngineNode,
	nodeById: Map<string, DiagramNode>,
	palette: string[],
	style: DiagramStyleIntensity,
	{ colorTransform, themeLightColor }: DiagramData,
): { collected: RenderedEngineNode[]; order: DrawnNode[] } {
	const out: RenderedEngineNode[] = [];
	const roleColors = colorTransform?.roleColors;
	const paintLabel = labelPainter({ roles: roleColors, light: themeLightColor });
	let connectors = 0;
	const order: DrawnNode[] = [];
	// `moveWith` only ever pairs SIBLINGS (same parent), so the merge is
	// scoped to one node's `children` at a time; `[root]` is a trivial
	// one-element "sibling group" with nothing to merge.
	const visitSiblings = (siblings: EngineNode[]): void => {
		const { extraIdsByTarget, suppressed, carrierByTarget } = computeMoveWithMerge(siblings);
		for (const node of siblings) {
			if (node.alg.type === 'conn') {
				const index = out.length + connectors;
				const arrow = buildConnectorNode(node, index, connectors, palette, roleColors);
				if (arrow) {
					connectors++;
					order.push({ rendered: arrow, offset: node.shape?.zOrderOff ?? 0 });
				}
			} else if (!suppressed.has(node)) {
				const mergedIds = extraIdsByTarget.get(node.name);
				const rendered = buildRenderedNode(
					node,
					out.length,
					nodeById,
					palette,
					style,
					paintLabel,
					mergedIds,
				);
				if (rendered) {
					// The folded carrier sizes the text only when it is the text
					// algorithm itself ("Basic Pie"'s `wedgeTx`), not a decorative
					// `sp` riding along ("Organization Chart"'s `rootConnector`).
					const carrier = carrierByTarget.get(node.name);
					const textNode = carrier?.alg.type === 'tx' ? carrier : undefined;
					out.push({ node, rendered, mergedIds, textNode });
					order.push({ rendered, offset: node.shape?.zOrderOff ?? 0 });
				}
			}
			visitSiblings(node.children);
		}
	};
	visitSiblings([root]);
	return { collected: out, order };
}

function isFiniteGeometry(node: RenderedRectNode): boolean {
	return (
		Number.isFinite(node.x) &&
		Number.isFinite(node.y) &&
		Number.isFinite(node.width) &&
		Number.isFinite(node.height) &&
		node.width > 0 &&
		node.height > 0
	);
}

/**
 * Run the per-point engine for `smartArtData` in a `containerBounds.width` x
 * `containerBounds.height` PIXEL frame (this package's standard element unit)
 * and convert its output to the shared `SmartArtLayoutResult` shape.
 * Returns `undefined` when there is no layout definition, the engine cannot
 * parse it, the resolved tree needs an unimplemented algorithm, or the
 * result is not sane geometry - every case the caller should fall back from.
 */
export function runEngineLayout(
	smartArtData: DiagramData,
	containerBounds: { width: number; height: number },
	nodes: DiagramNode[],
	palette: string[],
	style: DiagramStyleIntensity,
): SmartArtLayoutResult | undefined {
	const rawXmlText = smartArtData.layoutDefinition?.rawXmlText;
	const widthPt = containerBounds.width * PT_PER_PX;
	const heightPt = containerBounds.height * PT_PER_PX;
	if (!rawXmlText || !(widthPt > 0) || !(heightPt > 0)) {
		return undefined;
	}
	const nodeById = new Map(nodes.map((n) => [n.id, n]));
	const metrics = textMetricsFor(resolveFontTable(smartArtData.themeMinorFont));
	const context: EngineLayoutContext = {
		textOf: (node) => nodeTextFor(node, sourceIdsOf(node), transitionLabelOf(node), nodeById),
		metrics,
		searchDepth: 0,
	};
	let run: ReturnType<typeof runSmartArtEngine>;
	try {
		run = runSmartArtEngine(smartArtData, rawXmlText, widthPt, heightPt, context);
	} catch {
		return undefined;
	}
	if (!run || !isFullySupported(run.root)) {
		return undefined;
	}
	const { collected: drawn, order } = collectRenderedNodes(
		run.root,
		nodeById,
		palette,
		style,
		smartArtData,
	);
	const collected = foldTextCarriers(drawn);
	applyEngineFonts(collected, nodeById, smartArtData.themeMinorFont);
	const kept = new Set(collected.map((entry) => entry.rendered));
	const hidden = new Set(drawn.map((entry) => entry.rendered).filter((node) => !kept.has(node)));
	const rendered = inDrawingOrder(order.filter((entry) => !hidden.has(entry.rendered)));
	if (rendered.length === 0 || !rendered.every(isFiniteGeometry)) {
		return undefined;
	}
	const routed = connectorLines(run.root);
	return {
		nodes: rendered,
		connectors: [],
		...(routed.lines.length > 0 || routed.missing ? { connectorLines: routed } : {}),
		shadowFilter: styleShadow(style),
		viewBox: `0 0 ${containerBounds.width} ${containerBounds.height}`,
		family: 'list',
	};
}
