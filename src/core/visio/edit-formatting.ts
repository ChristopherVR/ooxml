import type { VisioPackage } from './package';
import type { VisioFormatEdit } from './edit-formatting-commands';
import { afterSections, attribute, children } from './sheet';
import { shapesOf } from './edit-master-add';
import { fail, VisioPackageError } from './package-common';
import { visioFormulaCachedValue } from './formula';
import { formatsCharacters, formatsParagraphs, textFormattingWrites } from './edit-formatting-text';
import type { FormattedTextRange } from './edit-formatting-range';
import { shapeFormattingPlan, assertShapeFormattingPaintScope } from './edit-formatting-paint';
import { assertFormattingDependencies } from './edit-formatting-scope';
import { partsFollow, worksOutForParts } from './edit-formatting-siblings';
import type { ChangedCells } from './edit-follow-page';
import { holdsMembers } from './container-relationships';
import {
	assertInstanceLayersUnlocked,
	commitInstanceFormatting,
	formattingInstances,
	type FormattingInstance,
} from './edit-instance-format';
import { masterTemplate } from './edit-text-scope';
import { canonicalCell } from './edit-formatting-lookups';
import { formulaTakesValue } from './edit-geometry-admission';
import type { VisioSettingWrite } from './edit-setting-formula';
import { loadOnDemand } from './load-on-demand';
import { isDataGraphicCallout, isDataGraphicOwner } from './edit-data-graphic-owner';
import {
	assertEditableFormattingCell,
	assertShapeLocks,
	assertUnlayeredShape,
	effectiveShapeCell,
	formattingCell,
	type FormattingCategory,
	type FormattingRowContext,
} from './edit-style-admission';

function targetShape(root: Element, shapeId: string): Element {
	const containers = children(root, 'Shapes');
	if (containers.length !== 1)
		fail('UNSUPPORTED_FORMAT_EDIT', 'One local Shapes container is required.');
	const candidates = children(containers[0], 'Shape').filter(
		(shape) => attribute(shape, 'ID') === shapeId,
	);
	if (candidates.length !== 1)
		fail('EDIT_TARGET_NOT_FOUND', 'A unique top-level local shape is required.');
	const shape = candidates[0]!;
	if (
		shape.hasAttribute('Master') ||
		shape.hasAttribute('MasterShape') ||
		shape.hasAttribute('Del') ||
		// A shape with a data graphic is a group of callouts, formatted as the shape it was. A
		// group that has one is still a group.
		(!(isDataGraphicOwner(shape) && shapesOf(shape).every(isDataGraphicCallout)) &&
			(children(shape, 'Shapes').length ||
				!['Shape', undefined].includes(attribute(shape, 'Type')))) ||
		children(shape, 'ForeignData').length ||
		children(shape, 'Rel').length
	)
		fail(
			'UNSUPPORTED_FORMAT_EDIT',
			'Master, group, foreign, deleted and non-shape formatting is unsupported.',
		);
	return shape;
}
export interface FormattingWrite {
	name: string;
	value: string;
	unit?: string;
	formula?: string;
	/** Remove a stored unit: the value is a plain scalar (negative SpLine multiples). */
	dropUnit?: boolean;
	category: FormattingCategory;
}

/** What a command formatted, and what may follow it by formula. */
interface Following {
	readonly changed: ChangedCells;
	/** A formula on the page, or on another part of the stencil shape. */
	followed: boolean;
	/** The lookups of the shapes inside it: its own cells are then settled. */
	members: boolean;
	/** A cell of a part that it works out itself, and that other parts read, keeps its formula. */
	readonly keepsComputed: boolean;
}
const following = (keepsComputed: boolean): Following => ({
	changed: new Map(),
	followed: false,
	members: false,
	keepsComputed,
});

export async function applyFormattingEdit(
	pkg: VisioPackage,
	pagePaths: ReadonlySet<string>,
	roots: ReadonlyMap<string, Element>,
	document: Element,
	edit: VisioFormatEdit,
	check: () => void,
	/** Told of the cells of a group: kept is a protected one with another value than the asked one. */
	cellSeen?: (name: string, kept: boolean) => void,
): Promise<boolean> {
	const root = roots.get(edit.pageId);
	if (!root) fail('EDIT_TARGET_NOT_FOUND', 'Page does not exist.');
	// A stencil instance is planned on its effective sheet and saved as local overrides.
	const instances = await formattingInstances(root, edit.shapeId, masterTemplate(pkg));
	let follow = following(false);
	const settle = async (changed: boolean): Promise<boolean> => {
		if (changed && (follow.followed || follow.members)) {
			const { recalculateFollowers } = await loadOnDemand();
			try {
				await recalculateFollowers(roots, edit.pageId, follow.changed, masterTemplate(pkg), check, {
					keepTextSize: edit.type === 'format-text',
					...(follow.followed ? {} : { settledShape: edit.shapeId }),
				});
			} catch (error) {
				if (!(error instanceof VisioPackageError) || error.code.startsWith('LIMIT_')) throw error;
				fail(
					'EDIT_UNSUPPORTED_FORMAT_DEPENDENCY',
					`A cell that follows this formatting by formula cannot be worked out. ${error.message}`,
				);
			}
		}
		return changed;
	};
	const format = (instance: FormattingInstance | undefined, lenient: boolean) =>
		formatTarget(
			pkg,
			pagePaths,
			roots,
			document,
			edit,
			check,
			instance,
			root,
			lenient ? (cellSeen ?? (() => {})) : undefined,
			edit.type === 'format-text' && edit.range ? undefined : follow,
		);
	if (!instances || instances.length === 1) return settle(await format(instances?.[0], false));
	if (edit.type === 'format-text' && edit.range)
		fail('UNSUPPORTED_TEXT_RANGE', 'Select one part of the stencil group to format its text.');
	// A group and its sub-shapes, as Visio formats them: a part that is protected or cannot take
	// the formatting is passed over, and the command fails only when every part refused it.
	const formatParts = async (parts: readonly FormattingInstance[]): Promise<boolean> => {
		let changed = false;
		let accepted = false;
		let refusal: unknown;
		for (const instance of parts) {
			try {
				changed = (await format(instance, true)) || changed;
				accepted = true;
			} catch (error) {
				if (
					!(error instanceof VisioPackageError) ||
					error.code.startsWith('LIMIT_') ||
					error.code === 'INVALID_EDIT'
				)
					throw error;
				refusal ??= error;
			}
		}
		if (!accepted && refusal) throw refusal;
		// Only now: a part that read a formatted cell may have been given a value of its own as well.
		return settle(changed);
	};
	const restore = (await loadOnDemand()).rememberTree(root);
	try {
		return await formatParts(instances);
	} catch (error) {
		if (
			!(follow.followed || follow.members) ||
			!(error instanceof VisioPackageError) ||
			error.code !== 'EDIT_UNSUPPORTED_FORMAT_DEPENDENCY'
		)
			throw error;
		// What follows a cell cannot be worked out. One that is worked out itself is then kept too, and
		// the rest formatted, unless something follows that as well.
		restore();
		follow = following(true);
		try {
			const again = await formattingInstances(root, edit.shapeId, masterTemplate(pkg));
			const changed = await formatParts(again ?? []);
			if (!follow.followed) return changed;
		} catch {
			// The first reason is the one to tell.
		}
		throw error;
	}
}

async function formatTarget(
	pkg: VisioPackage,
	pagePaths: ReadonlySet<string>,
	roots: ReadonlyMap<string, Element>,
	document: Element,
	edit: VisioFormatEdit,
	check: () => void,
	instance: FormattingInstance | undefined,
	root: Element,
	/** A member of a group: a protected cell is passed over instead of refusing the command. */
	cellSeen: ((name: string, kept: boolean) => void) | undefined,
	/** Takes what was formatted, for the formulas that follow it. Without it such a formula refuses. */
	follow: Following | undefined,
): Promise<boolean> {
	const shape = instance?.view ?? targetShape(root, edit.shapeId);
	if (
		edit.type === 'format-shape' &&
		[edit.lineJumpCode, edit.lineJumpStyle, edit.lineJumpDirectionX, edit.lineJumpDirectionY].some(
			(value) => value !== undefined,
		) &&
		!(
			children(shape, 'Cell').some(
				(cell) => attribute(cell, 'N') === 'OneD' && Number(attribute(cell, 'V')) === 1,
			) ||
			['BeginX', 'EndX'].every((name) =>
				children(shape, 'Cell').some((cell) => attribute(cell, 'N') === name),
			)
		)
	)
		fail('INVALID_EDIT', 'Line jump settings require a connector.');
	if (instance) {
		const layers = children(shape, 'Cell').find((cell) => attribute(cell, 'N') === 'LayerMember');
		await assertInstanceLayersUnlocked(pkg, edit.pageId, attribute(layers, 'V'));
	} else assertUnlayeredShape(shape, document);
	assertShapeLocks(
		shape,
		document,
		edit.type === 'format-text' ? ['LockFormat', 'LockTextEdit'] : ['LockFormat'],
	);
	let writes: FormattingWrite[] = [];
	let rows: Map<string, FormattingRowContext> | undefined;
	let part: FormattedTextRange | undefined;
	if (edit.type === 'format-text') {
		if (edit.range)
			part = (await loadOnDemand()).splitFormattingRange(shape, document, edit, [
				...(formatsCharacters(edit) ? (['Character'] as const) : []),
				...(formatsParagraphs(edit) ? (['Paragraph'] as const) : []),
				...(edit.tabStops ? (['Tabs'] as const) : []),
			]);
		const plan = textFormattingWrites(shape, document, edit, check, part?.rows);
		writes = plan.writes;
		rows = plan.rows;
	} else {
		const plan = await shapeFormattingPlan(pkg, document, shape, edit, check);
		writes = plan.writes;
		rows = plan.rows;
	}
	const changed = new Map<string, Element | undefined>();
	/** Settings that go into the formula of their cell, or into the cell it names. */
	const taken = new Map<string, readonly VisioSettingWrite[]>();
	for (const write of writes) {
		check();
		const [section, index, name] = write.name.split('.');
		const rowContext = rows?.get(section!);
		const effective = effectiveShapeCell(shape, document, write.name, write.category, rowContext);
		const own = name ? rowContext!.local.get(index!) : shape;
		const asked = own && formattingCell(own, name ?? write.name);
		if (!instance && asked === effective && formulaTakesValue(asked)) {
			if (attribute(asked, 'V') === write.value) {
				cellSeen?.(write.name, false);
				continue;
			}
			const { visioSettingWrites } = await loadOnDemand();
			const plan = visioSettingWrites(shape, write.name, asked, write);
			if (plan) {
				taken.set(write.name, plan);
				for (const { name, node } of plan) {
					changed.set(name, node);
					// The long name of the value of a User or Shape Data row.
					if (/^(User|Prop)\.[^.]+$/i.test(name)) changed.set(`${name}.Value`, node);
				}
				continue;
			}
		}
		if (
			follow?.keepsComputed &&
			cellSeen &&
			instance &&
			worksOutForParts(instance, write.name, effective, check)
		) {
			cellSeen(write.name, attribute(effective, 'V') !== write.value);
			continue;
		}
		try {
			assertEditableFormattingCell(effective);
		} catch (error) {
			if (
				!cellSeen ||
				!(error instanceof VisioPackageError) ||
				error.code !== 'EDIT_PROTECTED_CELL'
			)
				throw error;
			cellSeen(write.name, attribute(effective, 'V') !== write.value);
			continue;
		}
		if (
			/^(ConLineJump(?:Code|Style|DirX|DirY)|LinePattern|FillPattern|FillGradientEnabled|LineGradientEnabled|LineColorTrans|FillForegndTrans|FillBkgndTrans|FillBkgnd|ShdwPattern|ShdwForegndTrans|ShapeShdwType|GlowColorTrans|ReflectionTrans|ReflectionSize|QuickStyle[A-Za-z]+)$/.test(
				write.name,
			) &&
			effective?.hasAttribute('U') &&
			visioFormulaCachedValue('0', attribute(effective, 'U')).unit !== 'scalar'
		)
			fail(
				'EDIT_FORMULA_UNIT',
				'Paint patterns, transparency and style selectors require scalar units.',
			);
		if (
			write.unit &&
			!/\.SpLine$/.test(write.name) &&
			effective?.hasAttribute('U') &&
			visioFormulaCachedValue('0', attribute(effective, 'U')).unit !==
				visioFormulaCachedValue('0', write.unit).unit
		)
			fail(
				'EDIT_FORMULA_UNIT',
				'Font size, paragraph indent, line weight and text block cells require matching units.',
			);
		const parent = name ? rowContext!.local.get(index!) : shape;
		const local = parent ? formattingCell(parent, name ?? write.name) : undefined;
		if (
			local &&
			attribute(local, 'F') !== 'Inh' &&
			attribute(local, 'V') === write.value &&
			(!write.formula || attribute(local, 'F') === write.formula) &&
			(!write.dropUnit || !local.hasAttribute('U'))
		) {
			cellSeen?.(write.name, false);
			continue;
		}
		changed.set(write.name, local);
	}
	if (!changed.size) {
		part?.discard();
		return false;
	}
	if (edit.type === 'format-shape')
		await assertShapeFormattingPaintScope(pkg, document, shape, edit, changed, check);
	await assertFormattingDependencies(
		pkg,
		pagePaths,
		roots,
		edit.pageId,
		shape,
		changed,
		check,
		instance?.view,
		{ followed: follow && (() => (follow.followed = true)) },
	);
	if (follow) {
		const target = instance?.instance ?? shape;
		follow.changed.set(attribute(target, 'ID')!, new Set([...changed.keys()].map(canonicalCell)));
		follow.followed ||= !!instance && partsFollow(instance, changed.keys(), check);
		follow.members ||= holdsMembers(target);
	} else if (instance && partsFollow(instance, changed.keys(), check))
		fail(
			'EDIT_UNSUPPORTED_FORMAT_DEPENDENCY',
			'Another part of the stencil shape reads a formatted cell; select the whole text to format it.',
		);
	if (taken.size > 1) {
		const settled = (await loadOnDemand()).settleSettingWrites([...taken.values()]);
		for (const [at, name] of [...taken.keys()].entries()) taken.set(name, settled[at]!);
	}
	for (const write of writes) {
		check();
		if (!changed.has(write.name)) continue;
		const plan = taken.get(write.name);
		if (plan) {
			(await loadOnDemand()).applySettingWrites(plan);
			continue;
		}
		const [sectionName, index, cellName] = write.name.split('.');
		let parent = shape;
		if (cellName) {
			const localRows = rows!.get(sectionName!)!.local;
			let row = localRows.get(index!);
			if (!row) {
				let section = children(shape, 'Section').find(
					(node) => attribute(node, 'N') === sectionName,
				);
				if (!section) {
					section = shape.ownerDocument!.createElementNS(shape.namespaceURI, 'Section');
					section.setAttribute('N', sectionName!);
					shape.insertBefore(section, afterSections(shape));
				}
				row = shape.ownerDocument!.createElementNS(shape.namespaceURI, 'Row');
				row.setAttribute(sectionName === 'User' ? 'N' : 'IX', index!);
				section.appendChild(row);
				localRows.set(index!, row);
			}
			parent = row;
		}
		let cell = formattingCell(parent, cellName ?? write.name);
		if (!cell) {
			cell = shape.ownerDocument!.createElementNS(shape.namespaceURI, 'Cell');
			cell.setAttribute('N', cellName ?? write.name);
			parent.insertBefore(
				cell,
				Array.from(parent.childNodes).find(
					(node) => node.nodeType === 1 && (node as Element).localName !== 'Cell',
				) ?? null,
			);
		}
		cell.setAttribute('V', write.value);
		if (write.unit) cell.setAttribute('U', write.unit);
		else if (write.dropUnit) cell.removeAttribute('U');
		if (write.formula) cell.setAttribute('F', write.formula);
		else if (attribute(cell, 'F') !== 'No Formula') cell.removeAttribute('F');
	}
	if (instance) {
		commitInstanceFormatting(
			instance,
			[...changed.keys()].filter((name) => !part?.made(name)),
		);
		if (part?.rows.size) part.commit(instance);
	}
	return true;
}
