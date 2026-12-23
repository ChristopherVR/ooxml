import type { VisioFormulaAst } from './formula';
import type { RuleEvaluator, RuleTarget } from './validation-evaluate';
import type { RulePage, RuleShape } from './validation-scope';
import {
	connectedShapes,
	glueCount,
	gluedShapes,
	isRelatedShapesFunction,
	relatedCount,
	relatedShapes,
	shapeRole,
} from './validation-sets';
import {
	errorValue,
	ruleBoolean,
	ruleNumber,
	ruleText,
	textOperand,
	unproven,
	type RuleValue,
} from './validation-values';

/**
 * The functions of validation rules, after Microsoft's "Introduction to Validation Rules in Visio"
 * (its table of validation functions): Role, OnLayer, ConnectedShapes, GluedShapes,
 * ContainerMembers, ListMembers, Callouts, ParentContainers, ShapesOnPage, AggCount and FilterSet,
 * with the ones rules use to name shapes (HASCATEGORY, NAME, MASTERNAME, SHAPETEXT, IS1D).
 * Its expressions may also call the ordinary ShapeSheet functions, computed as in a cell.
 * OnBoundaryOf is known only for a page without containers, where it is empty: Visio 16 gave no
 * result that says when a shape is on a boundary.
 * https://learn.microsoft.com/en-us/previous-versions/office/developer/office-2010/ff847470(v=office.14)
 */

/**
 * Every function a rule may call, with its fewest and most arguments. Visio refuses a formula that
 * calls an unknown function, or a known one wrongly, even where it is never reached, so a formula
 * with a name or a count that is not here is unproven as a whole. The ordinary functions and their
 * counts are those of [MS-VSDX] ("Function Token Definitions") and the ShapeSheet reference; EXP is
 * in neither.
 */
export const RULE_FUNCTIONS: ReadonlyMap<string, readonly [number, number]> = new Map([
	...Object.entries({
		AND: [1, 1024],
		OR: [1, 1024],
		NOT: [1, 1],
		IF: [3, 3],
		ISERROR: [1, 1],
		IFERROR: [2, 2],
		AGGCOUNT: [1, 1],
		FILTERSET: [2, 2],
		SHAPESONPAGE: [0, 0],
		GLUEDSHAPES: [1, 1],
		CONNECTEDSHAPES: [1, 1],
		CONTAINERMEMBERS: [0, 0],
		LISTMEMBERS: [0, 0],
		PARENTCONTAINERS: [0, 0],
		CALLOUTS: [0, 0],
		ONBOUNDARYOF: [0, 0],
		ROLE: [0, 0],
		IS1D: [0, 0],
		ONLAYER: [1, 1],
		HASCATEGORY: [1, 1],
		SHAPETEXT: [1, 1],
		NAME: [1, 1],
		MASTERNAME: [1, 1],
	} as Record<string, [number, number]>),
	...Object.entries({
		ABS: [1, 1],
		INT: [1, 1],
		ROUND: [2, 2],
		MIN: [1, 1024],
		MAX: [1, 1024],
		MODULUS: [2, 2],
		SUM: [1, 1024],
		SQRT: [1, 1],
		PI: [0, 0],
		PAGECOUNT: [0, 0],
		PAGENUMBER: [0, 0],
		SIGN: [1, 2],
		INTUP: [1, 1],
		TRUNC: [2, 2],
		CEILING: [1, 2],
		FLOOR: [1, 2],
		POW: [2, 2],
		LN: [1, 1],
		LOG10: [1, 1],
		SIN: [1, 1],
		COS: [1, 1],
		TAN: [1, 1],
		ASIN: [1, 1],
		ACOS: [1, 1],
		ATAN: [1, 1],
		ATAN2: [2, 2],
		SINH: [1, 1],
		COSH: [1, 1],
		TANH: [1, 1],
		DEG: [1, 1],
		RAD: [1, 1],
		ANG360: [1, 1],
		BITAND: [2, 2],
		BITOR: [2, 2],
		BITXOR: [2, 2],
		BITNOT: [1, 1],
		LEN: [1, 1],
		FIND: [2, 4],
		STRSAME: [2, 3],
		LOOKUP: [2, 2],
		LEFT: [1, 2],
		RIGHT: [1, 2],
		MID: [3, 3],
		UPPER: [1, 1],
		LOWER: [1, 1],
		TRIM: [1, 1],
		INDEX: [2, 4],
		SUBSTITUTE: [3, 5],
		REPLACE: [4, 4],
		CHAR: [1, 1],
	} as Record<string, [number, number]>),
]);

const pageSets = new WeakMap<RulePage, readonly RuleShape[]>();
const NONE: readonly RuleShape[] = [];

function text(value: RuleValue): string {
	return textOperand(value) ?? unproven('text');
}

/** NAME(): the universal name. One that Visio never renamed is not in the file. */
function shapeName(evaluator: RuleEvaluator, shape: RuleShape): string {
	if (!shape.saved) return unproven('NAME');
	const name = shape.attributes.get('NameU');
	const member = shape.attributes.has('MasterShape');
	// A part's name may be its master's: the reader no longer says which.
	if (name !== undefined) return member ? unproven('NAME') : name;
	if (member || !shape.attributes.has('Master')) return `Sheet.${shape.id}`;
	const master = evaluator.masterName(shape);
	return `${master.slice(0, master.lastIndexOf(':'))}.${shape.id}`;
}

function onLayer(evaluator: RuleEvaluator, shape: RuleShape, wanted: string): boolean {
	const cell = shape.layerMember;
	if (cell?.error !== undefined) return unproven('LayerMember');
	const member = cell?.value ?? '';
	if (!/^(?:\d{1,9}(?:;\d{1,9})*)?$/.test(member)) return unproven('LayerMember');
	if (!member) return false;
	evaluator.budget.spend(member.length >> 2);
	const same = (name: string) =>
		name === wanted ||
		(/\P{ASCII}/u.test(name + wanted)
			? unproven('ONLAYER')
			: name.toLowerCase() === wanted.toLowerCase());
	return member.split(';').some((index) => {
		const names = shape.page.layers.get(index);
		if (!names?.length) return unproven('LayerMember');
		const matches = names.map(same);
		// The local and the universal name differ, and only one of them is the wanted name.
		return matches.every((match) => match === matches[0]) ? matches[0]! : unproven('ONLAYER');
	});
}

function hasCategory(evaluator: RuleEvaluator, shape: RuleShape, wanted: string): boolean {
	if (!wanted) return false;
	const cell = shape.categories;
	if (!cell) return false;
	if (cell.error !== undefined || cell.value === undefined) return unproven('msvShapeCategories');
	if (wanted.includes(';') || wanted.trim() !== wanted) return unproven('HASCATEGORY');
	evaluator.budget.spend(cell.value.length >> 4);
	const categories = cell.value.split(';');
	if (categories.includes(wanted)) return true;
	return categories.some((category) => category.trim() === wanted)
		? unproven('HASCATEGORY')
		: false;
}

function shapesOnPage(evaluator: RuleEvaluator, target: RuleTarget): readonly RuleShape[] {
	if (target.kind === 'document') return unproven('SHAPESONPAGE');
	// Visio 16 finds no shapes for a group, a picture or a guide; every other shape gets them all.
	if (target.kind === 'shape' && target.shape.type !== 'Shape') return NONE;
	const { page } = target;
	let shapes = pageSets.get(page);
	if (!shapes) {
		evaluator.budget.spend(page.targets.length);
		pageSets.set(page, (shapes = page.targets));
	}
	return shapes;
}

function filterSet(
	evaluator: RuleEvaluator,
	shapes: readonly RuleShape[],
	source: string,
	filterDepth: number,
): readonly RuleShape[] {
	if (!source) return NONE;
	let results = evaluator.filtered.get(shapes);
	if (!results) evaluator.filtered.set(shapes, (results = new Map()));
	let result = results.get(source);
	if (!result) {
		result = shapes.filter((shape) =>
			evaluator.condition(source, { kind: 'shape', shape, page: shape.page }, filterDepth + 1),
		);
		results.set(source, result);
	}
	return result;
}

/** The value of a validation function, or undefined for a function of another kind. */
export function evaluateRuleFunction(
	evaluator: RuleEvaluator,
	name: string,
	args: readonly VisioFormulaAst[],
	target: RuleTarget,
	filterDepth: number,
	read: (node: VisioFormulaAst) => RuleValue,
): RuleValue | undefined {
	const set = (shapes: readonly RuleShape[]): RuleValue => ({ kind: 'set', shapes });
	const shape = (): RuleShape =>
		target.kind === 'shape' ? target.shape : unproven(`${name} of a ${target.kind}`);
	const members = (value: RuleValue) =>
		value.kind === 'set' ? value.shapes : unproven(`${name} of a value`);

	if (name === 'AGGCOUNT') {
		return ruleNumber(members(read(args[0]!)).length, true);
	}
	if (name === 'FILTERSET') {
		const shapes = members(read(args[0]!));
		const filter = args[1]!;
		// Its cells were read ahead, so the filter has to be written out.
		if (filter.kind !== 'string') return unproven('FILTERSET with a calculated filter');
		return set(filterSet(evaluator, shapes, filter.value, filterDepth));
	}
	if (name === 'SHAPESONPAGE') {
		return set(shapesOnPage(evaluator, target));
	}
	if (name === 'ONBOUNDARYOF') {
		const { page } = shape();
		evaluator.budget.spend(page.shapes.size);
		for (const { structure } of page.shapes.values())
			if (structure === undefined || /^(?:container|list)$/i.test(structure)) return unproven(name);
		return set(NONE);
	}
	if (name === 'GLUEDSHAPES' || name === 'CONNECTEDSHAPES') {
		const direction = read(args[0]!);
		const last = name === 'GLUEDSHAPES' ? 5 : 2;
		if (
			direction.kind !== 'number' ||
			direction.unit !== 'scalar' ||
			!Number.isInteger(direction.value) ||
			direction.value < 0 ||
			direction.value > last
		)
			return unproven(`${name} with another direction`);
		evaluator.budget.spend(glueCount(shape()));
		const shapesAt = name === 'GLUEDSHAPES' ? gluedShapes : connectedShapes;
		return set(shapesAt(shape(), direction.value));
	}
	if (isRelatedShapesFunction(name)) {
		evaluator.budget.spend(relatedCount(shape(), name));
		return set(relatedShapes(shape(), name));
	}
	if (name === 'ROLE' || name === 'IS1D') {
		if (target.kind === 'page') return errorValue();
		return name === 'ROLE' ? ruleNumber(shapeRole(shape()), true) : ruleBoolean(shape().oneD);
	}
	if (name === 'ONLAYER') {
		const layer = text(read(args[0]!));
		// Microsoft documents a layer check for pages, but Visio 16 gave an error for each page.
		if (target.kind === 'page') return errorValue();
		return ruleBoolean(onLayer(evaluator, shape(), layer));
	}
	if (name === 'HASCATEGORY') {
		const category = text(read(args[0]!));
		return ruleBoolean(hasCategory(evaluator, shape(), category));
	}
	if (name === 'SHAPETEXT') {
		const argument = args[0]!;
		if (
			argument.kind !== 'reference' ||
			argument.reference.cell.toLowerCase() !== 'thetext' ||
			argument.reference.shapeId !== undefined ||
			argument.reference.sheet ||
			argument.reference.page !== undefined
		)
			return unproven('SHAPETEXT of another shape');
		const own = shape().text;
		return own === null ? unproven('SHAPETEXT') : ruleText(own);
	}
	if (name === 'NAME' || name === 'MASTERNAME') {
		// In another language the name is the local one.
		const language = read(args[0]!);
		if (language.kind !== 'number' || (language.value !== 0 && language.value !== 750))
			return unproven(`${name} in another language`);
		return ruleText(
			name === 'NAME' ? shapeName(evaluator, shape()) : evaluator.masterName(shape()),
		);
	}
	return undefined;
}
