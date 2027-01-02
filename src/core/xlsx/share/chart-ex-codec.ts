// What of an extended chart a room carries: the frame's name and place, and the chart as checked data
// (`chart-ex-grammar.ts`). Each peer reads that into its own model and writes its own parts. The
// styles and colours of a file, its map outlines, print settings and extensions stay with the peer
// whose file has them, also when someone else changes the chart. Part of the chart engine.
import { parseChartExSpace } from '../../chart/ex/parse';
import type { ChartExSpace } from '../../chart/ex/model';
import { writeChartExSpace } from '../../chart/ex/write';
import { NS, buildXml, parseXml, type XmlElement } from '../../xml/index';
import { patchHidden } from '../edit/hidden';
import { showChartEx } from '../edit/chart-ex';
import type { DrawingAnchor, DrawingPlacement, UnsupportedDrawingObject } from '../model';
import { chartExFrameXml } from '../write/chart-ex';
import { CHART_EX_LIKE, CHART_EX_RULES, CHART_EX_TYPES } from './chart-ex-grammar';
import type { ShareTools } from './chart-ex-share';
import { hasOnly, isRecord, sameJson } from './checks';
import type { Tree } from './shape-tree';

export type ChartExDrawing = UnsupportedDrawingObject & { chartExSpace: ChartExSpace };

interface SharedChartEx {
	kind: 'chartEx';
	/** `cNvPr` and `cx:chartSpace`. */
	id: Tree;
	t: Tree;
	p?: DrawingPlacement;
	anchor: DrawingAnchor;
}
type Content = Omit<SharedChartEx, 'anchor'>;

export interface ChartExSpec {
	encode: (drawing: ChartExDrawing) => SharedChartEx | undefined;
	decode: (raw: unknown) => ChartExDrawing | undefined;
	adopt: (decoded: ChartExDrawing, local: ChartExDrawing) => void;
}

const ROOT = 'cx:chartSpace';
const MAX_SIZE = 1_048_576;
/** More extended charts than this on one sheet are not read from a room. */
const MAX_CHARTS = 1_000;

const rootOf = (xml: string): XmlElement => parseXml(xml).documentElement;
const identityOf = (root: XmlElement): XmlElement | undefined =>
	root.getElementsByTagNameNS(NS.xdr, 'cNvPr')[0];

/** Without the values a file caches of cells: each peer has the cells. */
function live(tree: Tree): Tree {
	const [name, attrs, ...content] = tree;
	const inner = content.map((child) => (typeof child === 'string' ? child : live(child)));
	const linked = name.endsWith('Dim') && inner.some((child) => child[0] === 'cx:f');
	return [name, attrs, ...(linked ? inner.filter((child) => child[0] !== 'cx:lvl') : inner)];
}

/** The model of a chart's markup; undefined when this build does not read all of it. */
function spaceOf(xml: string): ChartExSpace | undefined {
	const { chartExSpace, issues } = parseChartExSpace(xml);
	return issues.length ? undefined : chartExSpace;
}

/** What each chart was last sent or read as: an edit elsewhere must not serialize it again. */
const encodings = new WeakMap<
	ChartExDrawing,
	{ space: ChartExSpace; xml: string | undefined; content: Content | undefined }
>();

const note = (drawing: ChartExDrawing, content: Content | undefined): void =>
	void encodings.set(drawing, { space: drawing.chartExSpace, xml: drawing.sourceXml, content });

let ruled = false;

export function chartExSpec(tools: ShareTools): ChartExSpec {
	const { isTree, treeOf, treeXml } = tools;
	if (!ruled) tools.addRules('cx:', CHART_EX_RULES, CHART_EX_TYPES, CHART_EX_LIKE);
	ruled = true;
	let left = MAX_CHARTS;

	const isContent = (raw: Record<string, unknown>): boolean =>
		hasOnly(raw, {
			kind: (v) => v === 'chartEx',
			id: (v) => isTree(v, 'cNvPr'),
			t: (v) => isTree(v, ROOT),
			p: tools.isPlacement,
			anchor: tools.isPlacedAnchor,
		}) &&
		['kind', 'id', 't'].every((key) => Object.hasOwn(raw, key)) &&
		JSON.stringify(raw).length <= MAX_SIZE;
	const isShared = (raw: unknown): raw is SharedChartEx =>
		isRecord(raw) && Object.hasOwn(raw, 'anchor') && isContent(raw);

	function contentOf(drawing: ChartExDrawing): Content | undefined {
		const { chartExSpace: space, chartExIssues, sourceXml, placement } = drawing;
		// A chart with content this build does not read, or with the data of another file, stays here.
		if (chartExIssues?.length || space.chartData.externalData) return undefined;
		const root = sourceXml ? rootOf(sourceXml) : undefined;
		const identity = root && identityOf(root);
		const p = root ? tools.placementOf(root, true) : placement;
		const content = {
			kind: 'chartEx' as const,
			id: identity ? treeOf(identity, 'cNvPr') : (['cNvPr', { name: 'Chart' }] satisfies Tree),
			t: live(treeOf(rootOf(writeChartExSpace(space)), ROOT)),
			...(p && Object.keys(p).length && { p: { ...p } }),
		};
		return isContent(content) ? content : undefined;
	}

	function encode(drawing: ChartExDrawing): Content | undefined {
		const known = encodings.get(drawing);
		if (known?.space === drawing.chartExSpace && known.xml === drawing.sourceXml)
			return known.content;
		const content = contentOf(drawing);
		note(drawing, content);
		return content;
	}

	/** The chart of this peer changed to what the room has, with what the room does not carry. */
	function keepMarkup(
		local: ChartExDrawing,
		before: Content,
		now: Content,
	): ChartExDrawing | undefined {
		const next = { ...local };
		if (!sameJson(before.t, now.t)) {
			const root = rootOf(writeChartExSpace(local.chartExSpace));
			const space = tools.graft(root, ROOT, now.t) ? spaceOf(buildXml(root)) : undefined;
			if (!space) return undefined;
			showChartEx(next, space);
		}
		if (!sameJson(before.id, now.id)) {
			const root = local.sourceXml ? rootOf(local.sourceXml) : undefined;
			const identity = root && identityOf(root);
			if (!root || !identity || !tools.graft(identity, 'cNvPr', now.id)) return undefined;
			const hidden = isHidden(identity);
			next.sourceXml = patchHidden(buildXml(root), hidden);
			if (hidden) next.hidden = true;
			else delete next.hidden;
		}
		return sameJson(contentOf(next), now) ? next : undefined;
	}

	return {
		encode: (drawing) => {
			const content = encode(drawing);
			const shared = content && { ...content, anchor: structuredClone(drawing.anchor) };
			return shared && tools.isPlacedAnchor(shared.anchor) ? shared : undefined;
		},
		decode: (raw) => {
			if (left <= 0 || !isShared(raw)) return undefined;
			const space = spaceOf(treeXml(raw.t, true));
			if (!space) return undefined;
			left--;
			// The declarations are those this editor's writer makes.
			delete space.namespaceDeclarations;
			const { anchor, ...content } = structuredClone(raw);
			const frame = chartExFrameXml(treeXml(raw.id));
			const sourceXml = tools.own(
				tools.anchorXml(anchor, frame, raw.p?.editAs ?? 'twoCell', raw.p),
			);
			const drawing: ChartExDrawing = {
				kind: 'unsupported',
				description: '',
				anchor,
				sourceXml,
				...(isHidden(identityOf(rootOf(sourceXml))) && { hidden: true }),
				chartExSpace: space,
			};
			showChartEx(drawing, space);
			note(drawing, content);
			return drawing;
		},
		adopt: (decoded, local) => {
			const before = encode(local);
			const now = encode(decoded);
			if (!before || !now || !sameJson(before.p, now.p)) return;
			const { anchor } = decoded;
			const next =
				sameJson(before.t, now.t) && sameJson(before.id, now.id)
					? local
					: keepMarkup(local, before, now);
			if (!next) return;
			for (const key of Object.keys(decoded)) delete decoded[key as keyof ChartExDrawing];
			Object.assign(decoded, next, { anchor });
			if (next.chartEx) decoded.chartEx = { ...next.chartEx, anchor };
			note(decoded, now);
		},
	};
}

const isHidden = (identity: XmlElement | undefined): boolean =>
	/^(?:1|true)$/.test(identity?.getAttribute('hidden') ?? '');
