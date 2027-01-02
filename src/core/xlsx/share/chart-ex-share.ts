// Extended charts (waterfall, funnel, treemap...) as entries of a shared workbook: the frame's name and
// place, and the chart as checked data (`chart-ex-grammar.ts`). Each peer reads that into its own model
// and writes its own parts. The styles and colours of a file, its map outlines, print settings and
// extensions stay with the peer whose file has them, also when someone else changes the chart. Part of
// the code that loads apart (`late.ts`); the chart engine reads and writes the markup.
import type { ChartExSpace } from '../../chart/ex/model';
import type { XmlElement } from '../../xml/index';
import type { PartSpec } from '../collab/keyed';
import type { DrawingAnchor, DrawingPlacement, UnsupportedDrawingObject } from '../model';
import type { AssetCodecs } from './asset-share';
import { CHART_EX_LIKE, CHART_EX_RULES, chartExTypes } from './chart-ex-grammar';
import type { LateTools } from './late';
import { treeName } from './linked-share';
import type { Tree } from './shape-tree';

type ChartExDrawing = UnsupportedDrawingObject & { chartExSpace: ChartExSpace };

interface SharedChartEx {
	kind: 'chartEx';
	/** `cNvPr` and `cx:chartSpace`. */
	id: Tree;
	t: Tree;
	p?: DrawingPlacement;
	anchor: DrawingAnchor;
}
type Content = Omit<SharedChartEx, 'anchor'>;

const ROOT = 'cx:chartSpace';
const LEVEL = 'cx:lvl';
const MAX_SIZE = 1_048_576;
/** More extended charts than this on one sheet are not read from a room. */
const MAX_CHARTS = 1_000;

type Child = Tree | string;
const isLevel = (child: Child): boolean => child[0] === LEVEL;
/** The `cx:f` of a dimension whose values are those of cells. */
const sourceOf = ([name, , ...content]: Tree): Child | undefined =>
	name.endsWith('Dim') ? content.find((child) => child[0] === 'cx:f') : undefined;

/** `tree` with what `change` makes of the children of each dimension whose values are those of cells. */
function withDimensions(
	tree: Tree,
	change: (children: Child[], dimension: Tree, formula: string) => Child[],
): Tree {
	const [name, attrs, ...content] = tree;
	const source = sourceOf(tree);
	const children = source ? change(content, tree, String(source[2] ?? '')) : content;
	return [
		name,
		attrs,
		...children.map((child) => (typeof child === 'string' ? child : withDimensions(child, change))),
	];
}

/** Without the values that a file caches of cells for which `has` is true: each peer has those. */
const live = (tree: Tree, has: (formula: string) => boolean): Tree =>
	withDimensions(tree, (children, _, formula) =>
		has(formula) ? children.filter((child) => !isLevel(child)) : children,
	);

/** What the room has, with the values that `own` caches of the same cells where it has none. */
function withCaches(tree: Tree, own: Tree): Tree {
	const keyOf = (dimension: Tree): string =>
		JSON.stringify([dimension[0], dimension[1], sourceOf(dimension)]);
	const caches = new Map<string, Child[]>();
	withDimensions(own, (children, dimension) => {
		caches.set(keyOf(dimension), children.filter(isLevel));
		return children;
	});
	return withDimensions(tree, (children, dimension) =>
		children.some(isLevel) ? children : [...children, ...(caches.get(keyOf(dimension)) ?? [])],
	);
}

interface Encoding {
	space: ChartExSpace;
	xml: string | undefined;
	/** The cached formulas whose cells are gone. */
	gone: string;
	content: Content | undefined;
}
/** What each chart was last sent or read as: an edit elsewhere must not serialize it again. */
const encodings = new WeakMap<ChartExDrawing, Encoding>();

const isHidden = (identity: XmlElement | undefined): boolean =>
	/^(?:1|true)$/.test(identity?.getAttribute('hidden') ?? '');

export function chartExShare(tools: LateTools) {
	const { NS, buildXml, hasOnly, isRecord, isTree, parseXml, sameJson, treeOf, treeXml } = tools;
	tools.addRules('cx:', CHART_EX_RULES, chartExTypes(tools.isReference), CHART_EX_LIKE);

	const rootOf = (xml: string): XmlElement => parseXml(xml).documentElement;
	const identityOf = (root: XmlElement): XmlElement | undefined =>
		root.getElementsByTagNameNS(NS.xdr, 'cNvPr')[0];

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

	return ({ workbook, files: { sheet } }: AssetCodecs): PartSpec<ChartExDrawing> => {
		// A list is read and written with this only once the engine has loaded (`late.ts`).
		const kit = tools.chartKit()!;
		const scope = workbook.sheets.indexOf(sheet);
		const has = (formula: string): boolean => kit.hasChartExSource(workbook, scope, formula);
		let left = MAX_CHARTS;

		const markupOf = (space: ChartExSpace): XmlElement => rootOf(kit.writeChartExSpace(space));
		/** The model of a chart's markup; undefined when this build does not read all of it. */
		const spaceOf = (xml: string): ChartExSpace | undefined => {
			const { chartExSpace, issues } = kit.parseChartExSpace(xml);
			return issues.length ? undefined : chartExSpace;
		};
		const goneFrom = ({ chartData, plotArea }: ChartExSpace): string =>
			[...chartData.data, ...plotArea.series.flatMap(({ data }) => data ?? [])]
				.flatMap(({ dimensions }) => dimensions)
				.flatMap(({ formula, levels }) =>
					formula && levels.length && !has(formula.formula) ? [formula.formula] : [],
				)
				.join('\n');
		const note = (drawing: ChartExDrawing, content: Content | undefined): void =>
			void encodings.set(drawing, {
				space: drawing.chartExSpace,
				xml: drawing.sourceXml,
				gone: goneFrom(drawing.chartExSpace),
				content,
			});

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
				t: live(treeOf(markupOf(space), ROOT), has),
				...(p && Object.keys(p).length && { p: { ...p } }),
			};
			return isContent(content) ? content : undefined;
		}

		function encode(drawing: ChartExDrawing): Content | undefined {
			const known = encodings.get(drawing);
			if (
				known?.space === drawing.chartExSpace &&
				known.xml === drawing.sourceXml &&
				known.gone === goneFrom(drawing.chartExSpace)
			)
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
			const root = markupOf(local.chartExSpace);
			const own = treeOf(root, ROOT);
			// The cells a cache is of can be gone here only: nobody else has those values then.
			const wanted = withCaches(now.t, own);
			if (!sameJson(own, wanted)) {
				const space = tools.graft(root, ROOT, wanted) ? spaceOf(buildXml(root)) : undefined;
				if (!space) return undefined;
				kit.showChartEx(next, space);
			}
			if (!sameJson(before.id, now.id)) {
				const frame = local.sourceXml ? rootOf(local.sourceXml) : undefined;
				const identity = frame && identityOf(frame);
				if (!frame || !identity || !tools.graft(identity, 'cNvPr', now.id)) return undefined;
				const hidden = isHidden(identity);
				next.sourceXml = tools.patchHidden(buildXml(frame), hidden);
				if (hidden) next.hidden = true;
				else delete next.hidden;
			}
			const plain = (content: Content | undefined) =>
				content && { ...content, t: live(content.t, () => true) };
			return sameJson(plain(encode(next)), plain(now)) ? next : undefined;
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
				const frame = kit.chartExFrameXml(treeXml(raw.id));
				const sourceXml = tools.own(
					tools.anchorXml(anchor, frame, raw.p?.editAs ?? 'twoCell', raw.p),
				);
				const drawing: ChartExDrawing = {
					kind: 'unsupported',
					// As the reader calls one of a family it does not know.
					description: 'chart (newer type)',
					anchor,
					sourceXml,
					...(isHidden(identityOf(rootOf(sourceXml))) && { hidden: true }),
					chartExSpace: space,
				};
				kit.showChartEx(drawing, space);
				note(drawing, content);
				return drawing;
			},
			natural: treeName,
			adopt: (decoded, local) => {
				const part = local?.chartExPartName;
				// Two charts never have one part: the one that is there keeps it.
				const isTaken = sheet.drawings.some(
					(other) =>
						other !== local &&
						other.kind === 'unsupported' &&
						part !== undefined &&
						other.chartExPartName === part,
				);
				const before = local && !isTaken ? encode(local) : undefined;
				const now = encodings.get(decoded)?.content;
				if (!local || !before || !now || !sameJson(before.p, now.p)) return;
				const { anchor } = decoded;
				const next = keepMarkup(local, before, now);
				if (!next) return;
				const content = encodings.get(next)?.content;
				for (const key of Object.keys(decoded)) delete decoded[key as keyof ChartExDrawing];
				Object.assign(decoded, next, { anchor });
				if (next.chartEx) decoded.chartEx = { ...next.chartEx, anchor };
				note(decoded, content);
			},
			recall: true,
		};
	};
}
