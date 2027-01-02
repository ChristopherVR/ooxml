import { rootThemeSheet } from './theme-root';
import { memberResources } from './theme-resolve';
import { themeSheet } from './theme-sheet';
import { masterSheet, styleSheet, type StyleContext } from './style-inheritance';
import { metadata } from './metadata';
import { shapeMetadata, type VisioMetadataBudget } from './shape-metadata';
import { visioShapeStructure } from './shape-structure';
import { shapeLayers, type LayerBudget } from './layers';
import { VISIO_METADATA_TEXT_LIMIT } from './edit-metadata-commands';
import { VISIO_LOCK_CELLS, VISIO_LOCKS } from './shape-locks';
import { layerPaintSheet, ownPaint } from './layer-paint';
import { customPatternCells, hasCustomPattern } from './custom-pattern-cells';
import type { VisioGeometry, VisioLayer, VisioShape } from './model';
import { shapeTransformDetails, geometryPaths } from './geometry';
import {
	spanGroupGradients,
	usesGroupGradient,
	type VisioGradientSpan,
	type WaitingGradient,
} from './group-gradient';
import { composeAffine, IDENTITY_AFFINE, type AffineMatrix } from '../geometry/affine';
import { shapeConnections } from './shape-connections';
import { shapeSections } from './shape-sections';
import { adjustedPicture } from './picture-cells';
import { visioPictureClip } from './picture-clip';
import type { CurveWork } from './nurbs-flatten';
import type { PolylineBudget } from './polyline-budget';
import { readConnectorJumps } from './connector-jumps';
import { VisioPackageError } from './package';
import { MODEL_HEAP } from './memory-budget';
import { shapeStyle, shapeText, type Resources } from './style';
import { shadowScope } from './shadow';
import {
	emptySheet,
	mergeSheets,
	number,
	reportCachedErrors,
	type Cells,
	type RawShape,
	type Report,
	type Sheet,
	sectionRows,
} from './sheet';

const combinedStyleCache = new WeakMap<ShapeContext, Map<string, Sheet>>();
function combinedStyleSheet(shape: RawShape, context: ShapeContext): Sheet {
	const lineId = shape.attributes.get('LineStyle') ?? context.defaultStyles.get('LineStyle');
	const fillId = shape.attributes.get('FillStyle') ?? context.defaultStyles.get('FillStyle');
	const textId = shape.attributes.get('TextStyle') ?? context.defaultStyles.get('TextStyle');
	if (lineId === undefined && fillId === undefined && textId === undefined) return emptySheet();
	const key = `${lineId ?? ''}\0${fillId ?? ''}\0${textId ?? ''}`;
	let cache = combinedStyleCache.get(context);
	const cached = cache?.get(key);
	if (cached) return cached;
	let sheet = emptySheet();
	let cacheable = true;
	if (lineId !== undefined) {
		sheet = mergeSheets(sheet, styleSheet(lineId, 'LineStyle', context));
		if (!context.styleCache.has(`LineStyle:${lineId}`)) cacheable = false;
	}
	if (fillId !== undefined) {
		sheet = mergeSheets(sheet, styleSheet(fillId, 'FillStyle', context));
		if (!context.styleCache.has(`FillStyle:${fillId}`)) cacheable = false;
	}
	if (textId !== undefined) {
		sheet = mergeSheets(sheet, styleSheet(textId, 'TextStyle', context));
		if (!context.styleCache.has(`TextStyle:${textId}`)) cacheable = false;
	}
	if (cacheable) {
		if (!cache) {
			cache = new Map();
			combinedStyleCache.set(context, cache);
		}
		cache.set(key, sheet);
	}
	return sheet;
}

type TextBudget = Pick<ShapeContext, 'consumeText' | 'consumeParagraph'>;
/**
 * The text of a shape on a colored layer is read twice, but counts once toward the text limits. Of
 * the second reading only the paint of each run stays.
 */
const ownPaintBudget = ({ checkTime, chargeHeap }: ShapeContext): TextBudget => ({
	consumeText: () => {
		checkTime();
		chargeHeap(MODEL_HEAP.paint);
	},
	consumeParagraph: checkTime,
});

export interface ShapeContext extends StyleContext {
	visitSheet?: (
		id: string | undefined,
		effective: Sheet,
		local: Sheet | undefined,
		/** The shape with what it inherits from its master, and as it is written on the page. */
		source?: { shape: RawShape; own: RawShape },
	) => void;
	metadataBudget: VisioMetadataBudget;
	layerBudget: LayerBudget;
	masters: Map<string, RawShape[]>;
	/** Fill gradients that span a group which is still being read. */
	groupGradients?: WaitingGradient[];
	/** Collects the shapes with a custom pattern, by their geometry, for `custom-patterns.ts`. */
	patterned?: Map<VisioGeometry[], Cells> | undefined;
	layers: ReadonlyMap<string, VisioLayer>;
	defaultStyles: Map<string, string>;
	resources: Resources;
	maxShapes: number;
	maxShapeDepth: number;
	/** Current page size in pre-scale geometry units; infinite lines are clipped to it. */
	pageSize?: { width: number; height: number };
	/** A master without page dimensions uses its local box for infinite-line thumbnails. */
	clipToShape?: boolean;
	shapeCount: number;
	/** Charges the heap a part of the model will take to the read's memory budget. */
	chargeHeap: (bytes: number) => void;
	consumeExpansion: () => void;
	consumeGeometry: () => void;
	/** Without it a long polyline counts as geometry, vertex by vertex. */
	polylines?: PolylineBudget | undefined;
	consumeCurveWork: CurveWork;
	consumeText: (length: number) => void;
	consumeParagraph: () => void;
}
/** The highest number that a shape or one of its members has as its ID. */
function lastId(shape: RawShape): number {
	return shape.children.reduce(
		(last, child) => (child.deleted ? last : Math.max(last, lastId(child))),
		Number(shape.id),
	);
}
/**
 * An instance with what it inherits from its master. `removed` has the members of the master that were
 * deleted from it: Visio lists those of all levels in the instance itself, not in the group they were in.
 */
function mergeShape(
	base: RawShape,
	local: RawShape,
	context: ShapeContext,
	removed: ReadonlySet<string> = removedMembers(local),
): RawShape {
	context.consumeExpansion();
	const inherited: RawShape[] = [];
	const used = new Set<RawShape>();
	const replacements = new Map<string, RawShape>();
	for (const candidate of local.children) {
		const masterShape = candidate.attributes.get('MasterShape');
		if (
			!candidate.attributes.has('Master') &&
			masterShape !== undefined &&
			!replacements.has(masterShape)
		)
			replacements.set(masterShape, candidate);
	}
	// Visio numbers the members in this order. One without a name for its master shape is the one its
	// number falls on: a member that was replaced.
	const unnamed = new Map<number, RawShape>();
	for (const shape of local.children)
		if (
			!shape.attributes.has('Master') &&
			!shape.attributes.has('MasterShape') &&
			!unnamed.has(Number(shape.id))
		)
			unnamed.set(Number(shape.id), shape);
	let last = Number(local.id);
	for (const original of base.children) {
		// A shape the user added can have the number of a member that was deleted.
		const replacement =
			replacements.get(original.id) ??
			(removed.has(original.id) ? undefined : unnamed.get(last + 1));
		if (replacement) {
			used.add(replacement);
			if (replacement.deleted) continue;
			inherited.push(mergeShape(original, replacement, context, removed));
			last = lastId(replacement);
		} else if (!removed.has(original.id))
			inherited.push(cloneInherited(original, local.id, context, removed));
	}
	inherited.push(...local.children.filter((shape) => !used.has(shape) && !shape.deleted));
	const ownFields = new Set(
		sectionRows(local, 'Field')
			.filter((row) => row.cells.get('Value')?.value !== undefined)
			.map((row) => row.index),
	);
	const result: RawShape = {
		...base,
		...local,
		...mergeSheets(masterSheet(base, local.attributes, context.styles), local),
		attributes: new Map([...base.attributes, ...local.attributes]),
		...((local.text ?? base.text) ? { text: local.text ?? base.text } : {}),
		...(base.text && (local.text || sectionRows(local, 'Field').length)
			? { masterText: base.text, ownFields }
			: {}),
		...(base.data || local.data ? { data: { ...base.data, ...local.data } } : {}),
		children: inherited,
		foreign: local.foreign || base.foreign,
	};
	if (local.foreign && !local.image) delete result.image;
	if (local.foreign && !local.foreignVector) delete result.foreignVector;
	if (local.foreign && !local.embeddedObject) delete result.embeddedObject;
	if (local.foreign && !local.oleObject) delete result.oleObject;
	if (local.foreign && !local.leftOut) delete result.leftOut;
	return result;
}
const removedMembers = (instance: RawShape): ReadonlySet<string> =>
	new Set(
		instance.children
			.filter((child) => child.deleted)
			.map((child) => child.attributes.get('MasterShape') ?? ''),
	);
function cloneInherited(
	shape: RawShape,
	parentId: string,
	context: ShapeContext,
	removed: ReadonlySet<string>,
): RawShape {
	context.consumeExpansion();
	const id = metadata(`${parentId}:master:${shape.id}`, 1024, 'Inherited shape ID');
	return {
		...shape,
		id,
		children: shape.children
			.filter((child) => !removed.has(child.id))
			.map((child) => cloneInherited(child, id, context, removed)),
	};
}
/** The members of a group, which inherit the theme indices it sets. */
function memberShapes(
	raw: RawShape[],
	group: Sheet,
	context: ShapeContext,
	depth: number,
	masterStack: readonly string[],
	toPage: AffineMatrix,
): VisioShape[] {
	if (!raw.length) return [];
	const { resources } = context;
	context.resources = memberResources(group.cells, resources);
	try {
		return normalizeShapes(raw, context, depth, masterStack, toPage);
	} finally {
		context.resources = resources;
	}
}
/** A shape with what it inherits from its master, and the masters it is an instance of by now. */
function inheritMaster(
	original: RawShape,
	context: ShapeContext,
	masterStack: readonly string[],
	report: Report,
): { shape: RawShape; stack: readonly string[] } {
	let shape = original;
	const masterId = original.attributes.get('Master');
	// Only what comes from masters can go on without end. A shape that is written on the page may be in
	// another instance of its own master (`nested-instances-native.md`).
	const outer = original.id.includes(':master:') ? masterStack : [];
	let stack = outer;
	if (masterId !== undefined) {
		const master = context.masters.get(masterId);
		if (outer.includes(masterId))
			report(
				'master-inheritance-cycle',
				`Master ${masterId} has cyclic inheritance; that inheritance was omitted.`,
			);
		else if (master) {
			stack = [...outer, masterId];
			const base = master[0];
			if (base && master.length === 1) {
				if (base.attributes.has('Master'))
					report(
						'unsupported-master-chain',
						'A master root inherits another master; only its locally saved properties are used.',
					);
				shape = mergeShape(base, original, context);
				if (
					['Width', 'Height'].some(
						(key) =>
							original.cells.has(key) &&
							number(original.cells, key, 0) !== number(base.cells, key, 0),
					) &&
					[...base.sections.values()].some(
						(section) =>
							section.name === 'Geometry' &&
							[...section.rows.values()].some((row) => !row.type.startsWith('Rel')),
					)
				)
					report(
						'master-resize-cached-values',
						'Resized master geometry uses inherited cached absolute values; formulas are not recalculated.',
					);
			} else
				shape = mergeShape(
					{
						...emptySheet(),
						id: original.id,
						attributes: new Map(),
						children: master,
						foreign: false,
						deleted: false,
					},
					original,
					context,
				);
		} else report('missing-master', `Master ${masterId} could not be resolved.`);
	}
	return { shape, stack };
}
/**
 * Visits shapes and their members with the cells they are drawn with, and reads nothing else of
 * them. `shape` has the cells and members of its master, `original` those before that.
 */
export function visitShapeSheets(
	raw: readonly RawShape[],
	context: ShapeContext,
	visit: (shape: RawShape, sheet: Sheet, original: RawShape) => void,
	masterStack: readonly string[] = [],
): void {
	for (const original of raw) {
		if (original.deleted) continue;
		context.checkTime();
		const { shape, stack } = inheritMaster(original, context, masterStack, () => undefined);
		visit(shape, mergeSheets(combinedStyleSheet(shape, context), shape), original);
		visitShapeSheets(shape.children, context, visit, stack);
	}
}
export function normalizeShapes(
	raw: RawShape[],
	context: ShapeContext,
	depth = 0,
	masterStack: readonly string[] = [],
	parentToPage: AffineMatrix = IDENTITY_AFFINE,
): VisioShape[] {
	if (depth > context.maxShapeDepth)
		throw new VisioPackageError('SHAPE_DEPTH_LIMIT', 'Shape nesting depth limit exceeded.');
	return raw
		.filter((shape) => !shape.deleted)
		.map((original) => {
			context.checkTime();
			if (++context.shapeCount > context.maxShapes)
				throw new VisioPackageError('SHAPE_LIMIT', 'Shape count limit exceeded.');
			context.chargeHeap(MODEL_HEAP.shape);
			const report: Report = (code, message, extra) =>
				context.report(code, message, { ...extra, shapeId: original.id });
			const masterId = original.attributes.get('Master');
			const { shape, stack } = inheritMaster(original, context, masterStack, report);
			let sheet = mergeSheets(combinedStyleSheet(shape, context), shape);
			reportCachedErrors(sheet, report);
			sheet = rootThemeSheet(sheet, context.resources, report);
			const oneD =
				number(sheet.cells, 'OneD', 0, report) !== 0 ||
				(sheet.cells.has('BeginX') && sheet.cells.has('EndX'));
			const beginX = number(sheet.cells, 'BeginX', 0, report),
				beginY = number(sheet.cells, 'BeginY', 0, report);
			const endX = number(sheet.cells, 'EndX', beginX + 1, report),
				endY = number(sheet.cells, 'EndY', beginY, report);
			const width = Math.max(
				0,
				number(sheet.cells, 'Width', oneD ? Math.hypot(endX - beginX, endY - beginY) : 1, report),
			);
			const height = Math.max(0, number(sheet.cells, 'Height', oneD ? 0 : 1, report));
			if (oneD && sheet.cells.has('BeginX') && !sheet.cells.has('PinX')) {
				sheet.cells.set('PinX', { value: String((beginX + endX) / 2) });
				sheet.cells.set('PinY', { value: String((beginY + endY) / 2) });
				if (!sheet.cells.has('Angle'))
					sheet.cells.set('Angle', { value: String(Math.atan2(endY - beginY, endX - beginX)) });
			}
			const type = shape.attributes.get('Type');
			context.visitSheet?.(shape.id, sheet, shape.id.includes(':master:') ? undefined : original, {
				shape,
				own: original,
			});
			const mode =
				(type === 'Group' || shape.children.length) && sheet.cells.has('DisplayMode')
					? number(sheet.cells, 'DisplayMode', NaN, report)
					: undefined;
			const groupDisplayMode = mode === 0 || mode === 1 || mode === 2 ? mode : undefined;
			if (mode !== undefined && groupDisplayMode === undefined)
				report('invalid-group-display-mode', 'Invalid cached group display mode was ignored.');
			if (
				(shape.foreign || type === 'Foreign') &&
				!shape.image &&
				!shape.foreignVector &&
				!shape.embeddedObject &&
				!shape.oleObject &&
				!shape.leftOut
			)
				report(
					'unsupported-foreign-object',
					'This foreign object is not a supported embedded image or bounded vector and is not rendered.',
				);
			const transformDetails = shapeTransformDetails(sheet.cells, width, height, report);
			if (type === 'Guide') report('hidden-guide', 'Guide shapes are retained but hidden.');
			const pictureClip =
				shape.image || shape.foreignVector
					? visioPictureClip(
							sheet,
							width,
							height,
							report,
							context.consumeGeometry,
							context.consumeCurveWork,
							context.polylines,
						)
					: undefined;
			const membership = shapeLayers(sheet, context.layers, report, context.layerBudget);
			const themedSheet = themeSheet(sheet, context.resources, report);
			const paintSheet = layerPaintSheet(themedSheet, membership.layerIds, context.layers);
			const cachedNoShow = number(sheet.cells, 'NoShow', sheet.cells.has('NoShow') ? NaN : 0);
			const nonPrinting = number(sheet.cells, 'NonPrinting', NaN);
			const toPage = composeAffine(parentToPage, transformDetails.transform);
			const geometry = geometryPaths(
				themedSheet,
				width,
				height,
				report,
				context.consumeGeometry,
				context.consumeCurveWork,
				context.pageSize
					? { toPage, ...context.pageSize }
					: context.clipToShape
						? {
								toPage: IDENTITY_AFFINE,
								width: width > 0 ? width : 1,
								height: height > 0 ? height : 1,
							}
						: undefined,
				context.polylines,
			);
			if (context.patterned && hasCustomPattern(paintSheet.cells))
				context.patterned.set(geometry, customPatternCells(paintSheet.cells));
			const { resources } = context;
			const readStyle = (from: Sheet, note: Report, span?: VisioGradientSpan) =>
				shadowScope(
					shapeStyle(from, resources, note, width, height, geometry, toPage, span),
					from.cells,
					type === 'Group' || shape.children.length > 0,
					depth > 0,
				);
			const readPaint = (from: Sheet, note: Report, budget: TextBudget) => ({
				style: readStyle(from, note),
				text: shapeText(
					from,
					shape.text,
					width,
					height,
					context.resources,
					note,
					budget.consumeText,
					budget.consumeParagraph,
					depth === 0 &&
						masterId === undefined &&
						!sheet.cells.get('LockTextEdit')?.error &&
						!sheet.cells.get('LockTextEdit')?.formula &&
						number(sheet.cells, 'LockTextEdit', 0, note) === 0,
					shape.masterText,
					shape.ownFields,
				),
			});
			let hasGeometry = false;
			for (const s of sheet.sections.values()) {
				if (s.name === 'Geometry') {
					hasGeometry = true;
					break;
				}
			}
			if (
				!geometry.length &&
				!hasGeometry &&
				!shape.foreign &&
				!shape.text &&
				!shape.children.length &&
				!oneD &&
				type !== 'Guide'
			)
				report('missing-geometry', 'Shape has no supported cached geometry.');
			const own =
				paintSheet === themedSheet
					? undefined
					: readPaint(themedSheet, () => {}, ownPaintBudget(context));
			const groupGradients = (context.groupGradients ??= []);
			const outside = groupGradients.length;
			const result: VisioShape = {
				...shapeMetadata(sheet, report, context.metadataBudget),
				...(oneD ? readConnectorJumps(sheet.cells, report) : {}),
				...structureOf(sheet),
				id: shape.id,
				name: shape.attributes.get('Name') ?? shape.attributes.get('NameU') ?? `Shape ${shape.id}`,
				...(shape.attributes.get('NameU') && { nameU: shape.attributes.get('NameU')! }),
				...(original.attributes.get('UniqueID') && {
					uniqueId: original.attributes.get('UniqueID')!,
				}),
				kind:
					shape.foreign || type === 'Foreign'
						? 'foreign'
						: type === 'Group' || shape.children.length
							? 'group'
							: oneD
								? 'connector'
								: 'shape',
				width,
				height,
				...(groupDisplayMode === undefined ? {} : { groupDisplayMode }),
				...transformDetails,
				...shapeConnections(
					sheet,
					original,
					masterId !== undefined,
					transformDetails.transform,
					oneD,
					report,
				),
				...shapeSections(sheet, original, masterId !== undefined, report),
				geometry,
				...readPaint(paintSheet, report, context),
				...(own ? { ownPaint: ownPaint(own.style, own.text) } : {}),
				hidden:
					membership.hidden || type === 'Guide' || number(sheet.cells, 'NoShow', 0, report) !== 0,
				visibility: {
					layerHidden: membership.hidden,
					guide: type === 'Guide',
					...(Number.isNaN(cachedNoShow) ? {} : { noShow: cachedNoShow !== 0 }),
					layerPrintSummary: membership.printSummary,
					...(Number.isNaN(nonPrinting) ? {} : { nonPrinting: nonPrinting !== 0 }),
				},
				layerIds: membership.layerIds,
				...shapeLocks(sheet),
				...specialOf(sheet, shape.data),
				children: memberShapes(shape.children, sheet, context, depth + 1, stack, toPage),
				...(masterId === undefined ? {} : { masterId }),
				...(shape.foreignVector
					? {
							foreignVector: {
								vector: shape.foreignVector,
								opacity: 1,
								x: number(sheet.cells, 'ImgOffsetX', 0, report),
								y: number(sheet.cells, 'ImgOffsetY', 0, report),
								width: Math.max(0, number(sheet.cells, 'ImgWidth', width, report)),
								height: Math.max(0, number(sheet.cells, 'ImgHeight', height, report)),
							},
						}
					: {}),
				...(shape.embeddedObject
					? {
							embeddedObject: {
								...shape.embeddedObject,
								opacity: Math.max(
									0,
									Math.min(1, 1 - number(sheet.cells, 'Transparency', 0, report)),
								),
								x: number(sheet.cells, 'ImgOffsetX', 0, report),
								y: number(sheet.cells, 'ImgOffsetY', 0, report),
								width: Math.max(0, number(sheet.cells, 'ImgWidth', width, report)),
								height: Math.max(0, number(sheet.cells, 'ImgHeight', height, report)),
							},
						}
					: {}),
				...(shape.oleObject ? { oleObject: shape.oleObject } : {}),
				...(pictureClip === undefined ? {} : { pictureClip }),
				...(shape.image
					? {
							image: adjustedPicture(
								{
									...shape.image,
									x: number(sheet.cells, 'ImgOffsetX', 0, report),
									y: number(sheet.cells, 'ImgOffsetY', 0, report),
									width: Math.max(0, number(sheet.cells, 'ImgWidth', width, report)),
									height: Math.max(0, number(sheet.cells, 'ImgHeight', height, report)),
								},
								sheet,
								report,
							),
						}
					: {}),
			};
			// A group that is itself painted over its group leaves its members to that one.
			const passesOn = depth > 0 && usesGroupGradient(paintSheet.cells);
			if (!passesOn)
				spanGroupGradients(result, toPage, groupGradients.splice(outside), context.checkTime);
			else if (result.style.fillGradient ?? own?.style.fillGradient)
				groupGradients.push({
					toPage,
					turns: number(paintSheet.cells, 'RotateGradientWithShape', 1) !== 0,
					paint: (span) => {
						result.style = readStyle(paintSheet, () => {}, span);
						if (own)
							result.ownPaint = ownPaint(
								readStyle(themedSheet, () => {}, span),
								own.text,
							);
					},
				});
			return result;
		});
}

function structureOf(sheet: Parameters<typeof visioShapeStructure>[0]) {
	const structure = visioShapeStructure(sheet);
	return structure ? { structure } : {};
}

/** The texts of the Shape Name dialog. One too long to edit there is left out. */
function specialOf(sheet: Sheet, data: RawShape['data']): Pick<VisioShape, 'special'> {
	const cell = (name: string) => {
		const found = sheet.cells.get(name);
		return found?.error === undefined ? found?.value : undefined;
	};
	const texts = [
		['data1', data?.[1]],
		['data2', data?.[2]],
		['data3', data?.[3]],
		['help', cell('HelpTopic')],
		['copyright', cell('Copyright')],
	].filter(([, value]) => value && value.length <= VISIO_METADATA_TEXT_LIMIT);
	return texts.length ? { special: Object.fromEntries(texts) } : {};
}

function shapeLocks(sheet: Parameters<typeof visioShapeStructure>[0]) {
	const set = VISIO_LOCKS.filter((name) => number(sheet.cells, VISIO_LOCK_CELLS[name], 0) !== 0);
	return set.length ? { locks: Object.fromEntries(set.map((name) => [name, true])) } : {};
}
