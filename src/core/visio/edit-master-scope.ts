import { geometryChangedCells, type VisioGeometryEdit } from './edit-commands';
import type { VisioPackage } from './package';
import { attribute, children } from './sheet';
import { editMasterWork } from './memory-budget';
import { related, indexedPart, visioXml } from './parts';
import { fail } from './package-common';
import { isPlannedMemberCell } from './edit-group-rotation';
import { visioGlueTriggerTarget, visioPointGlueTarget } from './edit-connector-glue';
import { connectRows, proveConnector, type ConnectorGlue } from './edit-connector';
import { isStencilConnector } from './edit-stencil-connector';
import { executableCellFormula, inertDoubleClickFormula } from './cell-formula';
import { analyzeVisioMasterFormula } from './formula-master';
import { createVisioDependencyQuery } from './edit-recalculate';
import {
	prepareMasterMovePins,
	emptyMasterMoveProof,
	type MasterMoveProof,
} from './edit-master-move';
import {
	masterCells,
	masterRoot,
	masterShapes,
	overlay,
	type MasterCellSource as Source,
} from './edit-master-index';
import { masterLayers } from './edit-master-layers';
import { masterIsolation } from './edit-master-isolated';
import { canonicalCell, formulaNames } from './edit-formatting-lookups';
import { sheetsNamed, unnamedReads } from './formula-unnamed-reads';

interface Binding {
	id: string;
	pageId: string;
	template: Element;
	instance?: Element;
	cells: Map<string, Source>;
	inheritedCells: ReadonlyMap<string, Source>;
	context: Map<string, Binding>;
	/** No text field shows on the sheet, so its text follows no cell. */
	textFieldFree?: boolean;
}
function problem(message: string): never {
	return fail('EDIT_UNSUPPORTED_PACKAGE_DEPENDENCY', message);
}

const TRANSFORM_CELLS = [
	'PinX',
	'PinY',
	'Width',
	'Height',
	'LocPinX',
	'LocPinY',
	'Angle',
	'FlipX',
	'FlipY',
];
function showsNoField({ instance, template, cells }: Binding): boolean {
	const text = children(instance, 'Text')[0] ?? children(template, 'Text')[0];
	return (
		![...cells.keys()].some((key) => /^fields?\./i.test(key)) &&
		(!text ||
			!Array.from(text.getElementsByTagName('*')).some(
				(node) => node.localName.toLowerCase() === 'fld',
			))
	);
}
const themeCell = /^(ColorSchemeIndex|EffectSchemeIndex|FontSchemeIndex|ThemeIndex|QuickStyle.*)$/i;
/** Prove that effective cells of active master instances cannot depend on the edited local shapes.
 * Definitions remain untouched. Unsupported formulas and unresolved scopes remain refused.
 */
export async function assertVisioMasterIndependence(
	pkg: VisioPackage,
	roots: ReadonlyMap<string, Element>,
	commands: readonly VisioGeometryEdit[],
	check: () => void,
	/** Collects the formulas on the page that follow an edited shape, which the caller then works out. */
	followers?: Set<Element>,
): Promise<MasterMoveProof> {
	const instances = [...roots].flatMap(([pageId, root]) =>
		masterShapes(root)
			.filter((shape) => shape.hasAttribute('Master'))
			.map((instance) => ({ pageId, instance })),
	);
	if (!instances.length) return emptyMasterMoveProof();
	const documentPart = await related(pkg, '', 'document');
	if (!documentPart) problem('Missing master document relationship.');
	const document = await visioXml(pkg, documentPart, 'VisioDocument');
	const mastersPart = await related(pkg, documentPart, 'masters', false);
	if (!mastersPart) {
		if (
			commands.some((command) =>
				instances.some(
					(item) =>
						item.pageId === command.pageId && attribute(item.instance, 'ID') === command.shapeId,
				),
			)
		)
			fail('UNSUPPORTED_GEOMETRY_EDIT', 'Active master definitions are missing.');
		problem('Active master definitions are missing.');
	}
	const definitions = new Map<string, Element>();
	for (const node of children(await visioXml(pkg, mastersPart, 'Masters'), 'Master')) {
		const id = attribute(node, 'ID');
		if (!id || definitions.has(id)) problem('Master IDs are ambiguous.');
		definitions.set(id, node);
	}
	const loaded = new Map<string, Element>();
	const bindings: Binding[] = [];
	const budget = editMasterWork(roots.values());
	let buildWork = budget;
	const charge = () => {
		check();
		if (--buildWork < 0) problem('Master effective-cell construction budget exceeded.');
	};
	const layers = masterLayers(document, check, charge);
	const isolation = masterIsolation(commands);
	const isolated = new Set<string>();
	const pageBindings = new Map<string, Binding>();
	const movingTargets = new Set<string>();
	for (const command of commands) {
		charge();
		if (command.type === 'move-shape')
			movingTargets.add(JSON.stringify([command.pageId, command.shapeId]));
	}
	const pageShapes = new Map<string, Element>();
	for (const [pageId, root] of roots)
		for (const shape of masterShapes(root)) {
			const id = attribute(shape, 'ID');
			if (!id) problem('Page shape ID is missing.');
			const key = JSON.stringify([pageId, id]);
			if (pageShapes.has(key)) problem('Page sheet IDs have ambiguous group scopes.');
			pageShapes.set(key, shape);
		}
	for (const { pageId, instance } of instances) {
		check();
		const masterId = attribute(instance, 'Master')!,
			definition = definitions.get(masterId);
		if (!definition) problem('Active master ID cannot be resolved.');
		let root = loaded.get(masterId);
		if (!root) {
			root = await visioXml(
				pkg,
				await indexedPart(pkg, mastersPart, definition, 'master'),
				'MasterContents',
			);
			loaded.set(masterId, root);
		}
		const base = masterRoot(root);
		if (!base) problem('The active master has no shape.');
		const rootId = attribute(base, 'ID') ?? '';
		// A master with several top-level shapes: the instance is a group with cells of its own,
		// and each shape of the master is bound to the member that names it.
		const grouped = base.parentNode === null;
		if (!grouped && !rootId) problem('Master root shape ID is missing.');
		if (grouped && attribute(instance, 'Type') !== 'Group')
			problem('The master has several shapes, but its instance is not a group.');
		const templates = grouped ? [base, ...layers.templates(root)] : layers.templates(root),
			context = new Map<string, Binding>();
		const locals = [instance, ...masterShapes(instance)];
		const byTemplate = new Map<string, Element>();
		const explicitRoot = attribute(instance, 'MasterShape');
		if (explicitRoot !== undefined && explicitRoot !== rootId)
			problem('Master root mapping is ambiguous.');
		byTemplate.set(rootId, instance);
		for (const local of locals.slice(1)) {
			if (local.hasAttribute('Master')) problem('Nested master inheritance is unsupported.');
			const id = attribute(local, 'MasterShape');
			if (id === undefined) continue;
			if (byTemplate.has(id)) problem('MasterShape mappings are ambiguous.');
			byTemplate.set(id, local);
		}
		// An instance no edit can reach needs no effective cells, only a valid master mapping.
		const alone =
			isolation.untouched(pageId, locals) &&
			locals.every((local) => isolation.readsItself(masterCells(local, charge))) &&
			templates.every(
				(template) =>
					isolation.readsItself(layers.cells(template)) &&
					isolation.readsItself(
						layers.styles(template, byTemplate.get(attribute(template, 'ID') ?? '')),
					),
			);
		const templateIds = new Set<string>();
		for (const template of templates) {
			charge();
			if (bindings.length >= 40_000) problem('Master effective binding limit exceeded.');
			check();
			if (template.hasAttribute('Master') || template.hasAttribute('MasterShape'))
				problem('Chained master definitions are unsupported.');
			const templateId = template === base ? rootId : attribute(template, 'ID');
			if (
				templateId === undefined ||
				(!templateId && template !== base) ||
				templateIds.has(templateId)
			)
				problem('Master-local sheet IDs are ambiguous.');
			templateIds.add(templateId);
			if (alone) continue;
			const local = byTemplate.get(templateId);
			const movedInstance =
				local === instance && movingTargets.has(JSON.stringify([pageId, attribute(local, 'ID')]));
			const inherited = layers.layer(template, local, movedInstance);
			// Each binding holds its own effective cells, so the copy is charged per instance.
			const cells = new Map<string, Source>();
			for (const [name, source] of inherited.cells) {
				charge();
				cells.set(name, source);
			}
			overlay(cells, masterCells(local, charge), 'instance', charge, new Map(inherited.aliases));
			const binding: Binding = {
				id: `${pageId}:${attribute(instance, 'ID')}:${templateId}`,
				pageId,
				template,
				cells,
				inheritedCells: inherited.cells,
				context,
				...(local ? { instance: local } : {}),
			};
			context.set(templateId, binding);
			bindings.push(binding);
			if (local) pageBindings.set(JSON.stringify([pageId, attribute(local, 'ID')]), binding);
		}
		for (const id of byTemplate.keys())
			if (!templateIds.has(id)) problem('MasterShape refers to a missing template.');
		if (alone)
			for (const local of locals) isolated.add(JSON.stringify([pageId, attribute(local, 'ID')]));
	}
	const movePins = prepareMasterMovePins(roots, commands, bindings, check, budget);
	const changed = commands.flatMap((command) =>
		geometryChangedCells(command).map((cell) => ({
			pageId: command.pageId,
			shapeId: command.shapeId,
			cell,
		})),
	);
	const query = createVisioDependencyQuery(roots, { check });
	// A fixed end reads the target's Connections.X/Y, which in turn read the edited Width and
	// Height. Only the exact point glue proven on a connector that applyGeometryEdit will
	// reroute owns that dependency. Other references to the same cells still fail below.
	const proven = new Map<Element, ConnectorGlue>();
	function reroutedPoint(pageId: string, node: Element): boolean {
		const name = attribute(node, 'N') ?? '';
		if (!/^(Begin|End)[XY]$/.test(name)) return false;
		const point = visioPointGlueTarget(attribute(node, 'F'));
		if (
			!point ||
			!commands.some(
				(command) =>
					command.pageId === pageId &&
					command.type === 'resize-shape' &&
					command.shapeId === point.shapeId,
			)
		)
			return false;
		const shape = node.parentNode as Element | null;
		const root = roots.get(pageId);
		if (!root || !shape || !isStencilConnector(shape)) return false;
		const glue = proven.get(shape) ?? proveConnector(root, attribute(shape, 'ID')!, shape);
		proven.set(shape, glue);
		const end = glue.ends[name.startsWith('Begin') ? 'begin' : 'end'];
		return glue.shape === shape && end?.target === point.shapeId && end.point === point.index;
	}
	/** What the deletions of a page take away: the shapes and all that lies inside them. */
	const gone = new Map<string, ReadonlySet<string | undefined>>();
	function deletedShapes(pageId: string, root: Element): ReadonlySet<string | undefined> {
		let ids = gone.get(pageId);
		if (!ids) {
			const targets = new Set(
				commands
					.filter((command) => command.pageId === pageId && command.type === 'delete-shape')
					.map((command) => command.shapeId as string | undefined),
			);
			const found = new Set(targets);
			for (const node of targets.size ? Array.from(root.getElementsByTagName('*')) : []) {
				check();
				if (node.localName !== 'Shape' || !targets.has(attribute(node, 'ID'))) continue;
				for (const inner of Array.from(node.getElementsByTagName('*')))
					if (inner.localName === 'Shape') found.add(attribute(inner, 'ID'));
			}
			gone.set(pageId, (ids = found));
		}
		return ids;
	}
	/**
	 * The glue of a stencil connector to a shape that is deleted, or to one inside it: the delete writer turns it into
	 * plain values (`releaseStencilGlue`) and refuses glue it cannot release.
	 */
	function releasedGlue(pageId: string, node: Element): boolean {
		const name = attribute(node, 'N') ?? '';
		const end = /^(Beg|End)(?:in)?(?:[XY]|Trigger)$/.exec(name)?.[1];
		const formula = executableCellFormula(attribute(node, 'F'));
		const shape = node.parentNode as Element | null;
		const root = roots.get(pageId);
		if (!end || !formula || !root || !shape?.hasAttribute('Master')) return false;
		const target = name.endsWith('Trigger')
			? visioGlueTriggerTarget(formula)
			: visioPointGlueTarget(formula)?.shapeId;
		if (!target || !deletedShapes(pageId, root).has(target)) return false;
		const from = `${end === 'Beg' ? 'Begin' : 'End'}X`;
		return connectRows(root).some(
			(row) =>
				attribute(row, 'FromSheet') === attribute(shape, 'ID') &&
				attribute(row, 'FromCell') === from &&
				attribute(row, 'ToSheet') === target,
		);
	}
	/** The cells the commands write on each shape, by lower-case name; `*` for a shape that goes. */
	const written = new Map<string, Set<string>>();
	const write = (pageId: string, shapeId: string, cell: string) => {
		const id = `${pageId}\0${shapeId}`;
		written.set(id, (written.get(id) ?? new Set()).add(cell.toLowerCase()));
	};
	for (const { type, pageId, shapeId } of commands)
		if (type === 'delete-shape') write(pageId, shapeId, '*');
	for (const { pageId, shapeId, cell } of changed) write(pageId, shapeId, cell);
	const directAffected = (pageId: string, shapeId: string, cell: string) => {
		const cells = written.get(`${pageId}\0${shapeId}`);
		return !!cells && (cells.has('*') || cells.has(cell.toLowerCase()));
	};
	const active = new Set<string>(),
		done = new Set<string>();
	const pageInputs = new Map<string, Binding>();
	const pageInput = (pageId: string, shapeId: string): Binding => {
		const id = JSON.stringify([pageId, shapeId]);
		const bound = pageBindings.get(id) ?? pageInputs.get(id);
		if (bound) return bound;
		const shape = pageShapes.get(id);
		if (!shape) problem('Local master override has a missing page reference.');
		const cells = new Map<string, Source>();
		for (const [name, node] of layers.styles(shape, shape))
			cells.set(name, { node, kind: 'style' });
		overlay(cells, masterCells(shape, charge), 'instance', charge);
		const result: Binding = {
			id: `page:${id}`,
			pageId,
			template: shape,
			instance: shape,
			cells,
			inheritedCells: new Map(),
			context: new Map(),
		};
		pageInputs.set(id, result);
		return result;
	};
	/** Whether the place, size or turn of a page shape, or of a group around it, changes. */
	const frameEdited = (pageId: string, of: Element | undefined): boolean => {
		if (!of) return true;
		for (
			let shape: Element | null | undefined = of;
			shape?.localName === 'Shape';
			shape = shape.parentElement?.parentElement
		) {
			const shapeId = attribute(shape, 'ID');
			if (shapeId === undefined) return true;
			for (const cell of TRANSFORM_CELLS)
				if (directAffected(pageId, shapeId, cell) || query({ pageId, shapeId, cell }, changed))
					return true;
		}
		return false;
	};
	const transformEdited = (binding: Binding): boolean =>
		frameEdited(
			binding.pageId,
			binding.instance ??
				[...binding.context.values()].find((item) => item.instance?.hasAttribute('Master'))
					?.instance,
		);
	let steps = 2 * budget;
	const inspect = (binding: Binding, name: string): void => {
		check();
		if (--steps < 0) problem('Master dependency proof exceeded its cell budget.');
		name = name.toLowerCase();
		// The ShapeSheet constants parse as names.
		if (name === 'true' || name === 'false') return;
		const pageShapeId = attribute(binding.instance, 'ID');
		if (pageShapeId !== undefined && directAffected(binding.pageId, pageShapeId, name))
			problem('Effective master cache depends on an edited page cell.');
		const id = JSON.stringify([binding.id, name]);
		if (done.has(id)) return;
		if (active.has(id) || active.size >= 64)
			problem('Master dependency proof is cyclic or too deep.');
		active.add(id);
		// Formulas name the first text rows as Char.x and Para.x.
		const source = binding.cells.get(name) ?? binding.cells.get(canonicalCell(name));
		if (!source) {
			const defaults: Record<string, string> = {
				locpinx: 'width',
				locpiny: 'height',
				txtwidth: 'width',
				txtheight: 'height',
				txtpinx: 'width',
				txtpiny: 'height',
				txtlocpinx: 'txtwidth',
				txtlocpiny: 'txtheight',
			};
			// Own keys only; a name like "constructor" must not read Object.prototype.
			const dimension = Object.hasOwn(defaults, name) ? defaults[name] : undefined;
			if (dimension) inspect(binding, dimension);
			// The transform event (a glued connector's _XFTRIGGER) changes only when the sheet or
			// a group around it is moved, resized, rotated or flipped.
			else if (name === 'eventxfmod') {
				if (transformEdited(binding))
					problem('Effective master cache depends on an edited page shape.');
			}
			// Text format cells left to the document defaults are never geometry-dependent.
			else if (!themeCell.test(name) && !/^(char|para)\./.test(name))
				problem(`Missing effective master reference ${name}.`);
		} else if (
			source.kind === 'instance' &&
			(isPlannedMemberCell(source.node) ||
				reroutedPoint(binding.pageId, source.node) ||
				releasedGlue(binding.pageId, source.node))
		) {
			// The resize, connector or delete writer refreshes this cache and checks its dependents.
		} else {
			const formula = executableCellFormula(attribute(source.node, 'F'));
			if (formula && !inertDoubleClickFormula(attribute(source.node, 'N') ?? '', formula)) {
				// A long formula takes as long to analyse as many short ones.
				steps -= formula.length >> 5;
				const textFieldFree = (binding.textFieldFree ??= showsNoField(binding));
				// A formula this proof cannot follow (menus, container lookups, add-on calls: every
				// Visio stencil shape has some) still cannot read another page shape without naming
				// its sheet, and within its own shape it must not name an edited cell.
				const opaque = (reason: string) => {
					// Page and document cells are not edited here; a sheet returned by a function
					// (a container lookup) is on the same page and counts only for the cell read from it.
					const own = formula.replace(/\b(ThePage|TheDoc)\s*!/gi, '');
					for (const match of own.matchAll(/\)\s*!\s*([A-Za-z_][A-Za-z_0-9.]*)/g))
						if (
							changed.some(
								(item) =>
									item.pageId === binding.pageId &&
									item.cell.toLowerCase() === match[1]!.toLowerCase(),
							)
						)
							problem(reason);
					// A numbered sheet may be a page shape (always, inside a string); its cell must
					// not be an edited or dependent one.
					const named = own
						.replace(/\)\s*!/g, '')
						.replace(/\bSheet\.(\d+)\s*!\s*([A-Za-z_][A-Za-z_0-9.]*)/gi, (_, sheet, cell) => {
							if (
								directAffected(binding.pageId, sheet, cell) ||
								query({ pageId: binding.pageId, shapeId: sheet, cell }, changed)
							)
								problem(reason);
							return '';
						});
					if (/[A-Za-z_0-9.]\s*!/.test(named)) problem(reason);
					if (pageShapeId !== undefined)
						for (const token of formulaNames(formula))
							if (directAffected(binding.pageId, pageShapeId, token)) problem(reason);
				};
				let analysis: ReturnType<typeof analyzeVisioMasterFormula> | undefined;
				try {
					analysis = analyzeVisioMasterFormula(formula, { textFieldFree });
				} catch (error) {
					opaque(
						`Cannot analyze effective master formula: ${error instanceof Error ? error.message : 'invalid formula'}`,
					);
				}
				if (analysis?.dynamic) opaque('Effective master formula has unknown dynamic dependencies.');
				if (source.kind === 'instance') {
					const unnamed = unnamedReads(formula);
					const reads = (shapeId: string) =>
						changed.some(
							(item) =>
								item.pageId === binding.pageId &&
								item.shapeId === shapeId &&
								unnamed!.known(item.cell.toLowerCase()),
						) ||
						unnamed!.cells.some((cell) =>
							query({ pageId: binding.pageId, shapeId, cell }, changed),
						) ||
						// By the page alone: an isolated instance has no effective cells here, though a group
						// around it can be edited.
						(unnamed!.around('angle') &&
							pageShapes.has(JSON.stringify([binding.pageId, shapeId])) &&
							frameEdited(
								binding.pageId,
								pageShapes.get(JSON.stringify([binding.pageId, shapeId])),
							));
					if (unnamed && [...sheetsNamed(formula)].some(reads)) {
						if (!followers) problem('Effective master cache depends on an edited page shape.');
						followers.add(source.node);
					}
				}
				for (const ref of analysis?.references ?? []) {
					if (
						analysis!.readsText &&
						ref.shapeId === undefined &&
						ref.cell.toLowerCase() === 'thetext'
					)
						continue;
					// Names an opaque formula mentions that are not cells of this shape (page and
					// document cells, function keywords) have nothing to follow.
					if (
						analysis!.dynamic &&
						ref.shapeId === undefined &&
						!binding.cells.has(ref.cell.toLowerCase())
					)
						continue;
					if (ref.shapeId === undefined) inspect(binding, ref.cell);
					else if (source.kind === 'template') {
						const target = binding.context.get(ref.shapeId);
						if (!target) problem('Missing master-local Sheet reference.');
						inspect(target, ref.cell);
					} else {
						if (source.kind === 'style')
							problem('Explicit sheet references in inherited master styles are ambiguous.');
						if (
							directAffected(binding.pageId, ref.shapeId, ref.cell) ||
							query({ pageId: binding.pageId, shapeId: ref.shapeId, cell: ref.cell }, changed)
						) {
							if (!followers || source.kind !== 'instance')
								problem('Effective master cache depends on an edited page shape.');
							followers.add(source.node);
							continue;
						}
						// What an isolated instance holds follows no edited cell.
						if (isolated.has(JSON.stringify([binding.pageId, ref.shapeId]))) continue;
						inspect(pageInput(binding.pageId, ref.shapeId), ref.cell);
					}
				}
				if (analysis?.readsText)
					for (const cell of binding.cells.keys())
						if (
							/^(character\.|paragraph\.|tabs\.|leftmargin$|rightmargin$|topmargin$|bottommargin$)/i.test(
								cell,
							)
						)
							inspect(binding, cell);
			}
		}
		active.delete(id);
		done.add(id);
	};
	for (const binding of bindings)
		for (const name of binding.cells.keys()) {
			// Skip only the two prepared local pin roots. Recursive inspect still refuses
			// any other effective formula that reaches an edited pin or its dependencies.
			const source = binding.cells.get(name);
			if (
				['pinx', 'piny'].includes(name) &&
				source?.kind === 'instance' &&
				movePins.pins.has(source.node)
			)
				continue;
			inspect(binding, name);
		}
	return movePins;
}
