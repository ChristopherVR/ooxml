import type { VisioOutline } from './connector-outline';
import type { PageOutlines, ShapeProblem } from './edit-connector-outline';
import { composeMatrix } from './edit-connector-world';
import type { MasterTemplate } from './edit-text-instance';
import { geometryPaths, transform } from './geometry';
import type { VisioMatrix } from './model';
import { VisioPackageError, type VisioPackage } from './package';
import { related, visioXml } from './parts';
import {
	attribute,
	child,
	children,
	emptySheet,
	mergeSheets,
	number,
	readSheet,
	sectionRows,
	type Sheet,
} from './sheet';
import {
	masterSheet,
	STYLE_CATEGORIES,
	styleSheet,
	type StyleCategory,
	type StyleContext,
} from './style-inheritance';
import { layersHideShape } from './visibility';

const IDENTITY: VisioMatrix = [1, 0, 0, 1, 0, 0];
const deleted = (node: Element) => ['1', 'true'].includes(attribute(node, 'Del') ?? '');
const styleIds = (sheet: Element) =>
	new Map(
		STYLE_CATEGORIES.flatMap((name) => {
			const value = attribute(sheet, name);
			return value === undefined ? [] : [[name as string, value] as const];
		}),
	);
const members = (shape: Element | undefined) =>
	children(child(shape, 'Shapes'), 'Shape').filter((member) => !deleted(member));
/** The master shapes deleted from the instance a shape is in: its own list names those of inner groups, too. */
function removedMembers(shape: Element | undefined): ReadonlySet<string | undefined> {
	let instance = shape;
	while (instance?.localName === 'Shape' && attribute(instance, 'Master') === undefined)
		instance = instance.parentNode?.parentNode as Element | undefined;
	return new Set(
		children(child(instance, 'Shapes'), 'Shape')
			.filter(deleted)
			.map((member) => attribute(member, 'MasterShape')),
	);
}

/**
 * What the shapes of these pages draw, as far as a straight connector ends on it: the geometry that
 * has a line or a fill, on a layer that shows. Read when a connector is laid out, since the shapes
 * change during the edit; the masters and styles they take cells from are read here.
 */
export async function outlineReaders(
	pkg: VisioPackage,
	pages: readonly (readonly [pageId: string, root: Element])[],
	template: MasterTemplate,
	check: () => void,
): Promise<Map<Element, PageOutlines>> {
	const documentPart = await related(pkg, '', 'document');
	const document = await visioXml(pkg, documentPart!, 'VisioDocument');
	const styles: StyleContext = {
		styles: new Map(
			children(child(document, 'StyleSheets'), 'StyleSheet').map((style) => [
				attribute(style, 'ID') ?? '',
				{
					sheet: readSheet(style),
					attributes: styleIds(style),
				},
			]),
		),
		styleCache: new Map(),
		report: () => {},
		checkTime: check,
	};
	const defaults = child(document, 'DocumentSheet');
	const masters = new Map<string, Element>();
	for (const [, root] of pages)
		for (const shape of Array.from(root.getElementsByTagName('Shape'))) {
			const id = attribute(shape, 'Master');
			if (id === undefined || masters.has(id)) continue;
			check();
			try {
				masters.set(id, await template(id));
			} catch (error) {
				// The reader of the drawing leaves out what such a master would add, too.
				if (!(error instanceof VisioPackageError) || error.code.startsWith('LIMIT_')) throw error;
			}
		}
	const pagesPart = await related(pkg, documentPart!, 'pages');
	const sheets = new Map(
		children(await visioXml(pkg, pagesPart!, 'Pages'), 'Page').map((page) => [
			attribute(page, 'ID') ?? '',
			child(page, 'PageSheet'),
		]),
	);
	return new Map(
		pages.map(([pageId, root]) => {
			const visible = new Map(
				sectionRows(readSheet(sheets.get(pageId)), 'Layer').map((row) => [
					row.index,
					number(row.cells, 'Visible', 1) !== 0,
				]),
			);
			return [
				root,
				{
					drawn: (shape, at) => read(shape, at, visible),
					every: (shape, problem) => read(shape, IDENTITY, visible, problem),
					effective,
				},
			];
		}),
	);

	function read(
		top: Element,
		at: VisioMatrix,
		visible: ReadonlyMap<string, boolean>,
		/** Take what neither line nor fill shows, too, and tell what cannot be read. */
		problem?: ShapeProblem,
	): VisioOutline[] {
		const result: VisioOutline[] = [];
		const report = (code: string) => problem?.(code);
		let owner = 0;
		const paint = (shape: Element, master: Element | undefined, category: StyleCategory): Sheet => {
			const id =
				attribute(shape, category) ??
				attribute(master, category) ??
				attribute(defaults, category) ??
				'0';
			return styles.styles.has(id) ? styleSheet(id, category, styles) : emptySheet();
		};
		/** `frame`: where the shape lies when the caller knows it. */
		const visit = (
			shape: Element,
			master: Element | undefined,
			parent: VisioMatrix,
			removed: ReadonlySet<string | undefined>,
			frame?: VisioMatrix,
		) => {
			check();
			const own = merged(shape, master);
			owner += 1;
			const { cells } = own;
			if (number(cells, 'NoShow', 0) !== 0) return;
			const width = number(cells, 'Width', 1),
				height = number(cells, 'Height', 1);
			const place =
				frame ??
				composeMatrix(
					parent,
					transform(
						number(cells, 'PinX', width / 2),
						number(cells, 'PinY', height / 2),
						number(cells, 'LocPinX', width / 2),
						number(cells, 'LocPinY', height / 2),
						number(cells, 'Angle', 0),
						number(cells, 'FlipX', 0) !== 0,
						number(cells, 'FlipY', 0) !== 0,
					),
				);
			// Visio looks past the connectors of a group, but not past its other lines.
			const connector =
				cells.has('BeginX') && cells.has('EndX') && number(cells, 'ObjType', 0) === 2;
			const layers = cells.get('LayerMember')?.value?.split(';') ?? [];
			if (!connector && !layersHideShape(layers.map((id) => visible.get(id.trim())))) {
				const pattern = (name: 'LinePattern' | 'FillPattern', category: StyleCategory) =>
					number(cells.has(name) ? cells : paint(shape, master, category).cells, name, 1) !== 0;
				const picture =
					attribute(shape, 'Type') === 'Foreign' || attribute(master, 'Type') === 'Foreign';
				if (picture) problem?.('picture');
				const line = picture || !!problem || pattern('LinePattern', 'LineStyle'),
					fill = picture || !!problem || pattern('FillPattern', 'FillStyle');
				if (line || fill)
					for (const geometry of geometryPaths(own, width, height, report, check, check))
						if ((geometry.fill && fill) || (geometry.stroke && line) || problem)
							result.push({ path: geometry.path, transform: place, fill: geometry.fill, owner });
			}
			// The members of a stencil shape are its master's, with what the page says of each.
			const inherited = new Map(
				members(master)
					.map((member) => [attribute(member, 'ID') ?? '', member] as const)
					.filter(([id]) => !removed.has(id)),
			);
			for (const member of shape === master ? [] : children(child(shape, 'Shapes'), 'Shape')) {
				const from = attribute(member, 'MasterShape');
				const own = attribute(member, 'Master');
				const source = own !== undefined ? masters.get(own) : from && inherited.get(from);
				if (own === undefined && from) inherited.delete(from);
				if (!deleted(member))
					visit(
						member,
						source || undefined,
						place,
						own === undefined ? removed : removedMembers(member),
					);
			}
			for (const member of inherited.values()) visit(member, member, place, removed);
		};
		visit(top, masterOf(top), at, removedMembers(top), problem ? undefined : at);
		return result;
	}

	function merged(shape: Element, master: Element | undefined): Sheet {
		return shape === master
			? readSheet(master)
			: mergeSheets(
					masterSheet(readSheet(master), styleIds(shape), styles.styles),
					readSheet(shape),
				);
	}

	function effective(shape: Element): ReturnType<PageOutlines['effective']> {
		const master = masterOf(shape);
		const text = child(shape, 'Text') ?? child(master, 'Text');
		return {
			sheet: merged(shape, master),
			styles: new Map([...(master ? styleIds(master) : []), ...styleIds(shape)]),
			...(text ? { text } : {}),
		};
	}

	/** The master shape a shape takes cells from, which for a member hangs on the groups around it. */
	function masterOf(shape: Element): Element | undefined {
		const own = attribute(shape, 'Master');
		if (own !== undefined) return masters.get(own);
		const id = attribute(shape, 'MasterShape');
		const group = shape.parentNode?.parentNode as Element | null | undefined;
		if (id === undefined || group?.localName !== 'Shape') return undefined;
		return members(masterOf(group)).find((member) => attribute(member, 'ID') === id);
	}
}
