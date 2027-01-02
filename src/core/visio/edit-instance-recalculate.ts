import { singleScope, type InstanceScope } from './edit-instance-scope';
import {
	effectiveFormula,
	effectiveNode,
	type InstanceCell,
	type InstanceSheet,
} from './edit-instance-sheet';
import {
	analyzeVisioFormula,
	evaluateVisioFormula,
	parseVisioFormula,
	visioFormulaCachedValue,
	type VisioFormulaAst,
	type VisioFormulaLimits,
	type VisioFormulaReference,
	type VisioFormulaUnit,
	type VisioFormulaValue,
} from './formula';
import {
	evaluatePlainFormula,
	MAX_PLAIN_TEXT,
	plainValueText,
	savedPlainValue,
	type VisioPlainValue,
} from './formula-plain';
import { visioPointGlueTarget } from './edit-connector-glue';
import { deferTextSize, textSizeFormula } from './edit-text-size-formula';
import { keepStaleCell } from './edit-stale-cells';
import { framesBetween, readsOne, sheetsNamed, unnamedReads } from './formula-unnamed-reads';
import { fail } from './package-common';
import { attribute } from './sheet';

/** A dependent cell this editor cannot compute; the caller decides whether that is fatal. */
class Unevaluable extends Error {}

/**
 * Sections whose cells are data, menus and scratch values: nothing is drawn from them directly.
 * A cache there that cannot be recomputed is left for Visio, which recalculates it on open, and
 * the result says so (`edit-stale-cells.ts`); a
 * drawn cell that depends on one still fails, because its own value cannot be computed.
 */
const PASSIVE = new Set([
	'User',
	'Property',
	'Actions',
	'ActionTag',
	'Hyperlink',
	'Scratch',
	'Reviewer',
	'Annotation',
]);
const LENGTHS =
	/^(width|height|pinx|piny|locpinx|locpiny|txtpinx|txtpiny|txtwidth|txtheight|txtlocpinx|txtlocpiny|beginx|beginy|endx|endy|lineweight|imgoffsetx|imgoffsety|imgwidth|imgheight)$/;

/** `undefined`: an untagged data cell (User, Scratch, Prop) takes whatever its formula yields. */
function expectedUnit(cell: InstanceCell): VisioFormulaUnit | undefined {
	const unit = attribute(cell.local, 'U') ?? attribute(cell.inherited, 'U');
	if (unit === undefined && cell.section && PASSIVE.has(cell.section.name)) return undefined;
	if (unit !== undefined) {
		try {
			return visioFormulaCachedValue('0', unit).unit;
		} catch {
			throw new Unevaluable();
		}
	}
	const name = cell.names[0]!;
	if (/^(angle|txtangle)$/.test(name)) return 'angle';
	if (LENGTHS.test(name)) return 'length';
	// Named rows (`Controls.Row_1`) carry no index for the pattern below to recognise.
	if (
		cell.section &&
		['Control', 'Connection'].includes(cell.section.name) &&
		/^(X|Y|XDyn|YDyn)$/.test(cell.name)
	)
		return 'length';
	return !cell.relative && /^(geometry\d+|connections|controls)\.[xy]\d+$/.test(name)
		? 'length'
		: 'scalar';
}

/**
 * An untagged User cell whose formula is a length written with a unit (`5MM*DropOnPageScale`)
 * holds inches, though the file records a bare number: a formula that adds it to a Height must
 * not be refused as mixing a length with a scalar.
 */
function untaggedLength(cell: InstanceCell): VisioFormulaUnit | undefined {
	if (cell.section?.name !== 'User') return undefined;
	const formula = effectiveFormula(cell);
	return formula && /^\s*[\d.]+\s*(?:MM|CM|IN|FT|M)\b/i.test(formula) ? 'length' : undefined;
}

interface Dependencies {
	ast?: VisioFormulaAst;
	/** The formula was written on the page: its `Sheet.N!` names are page shape IDs. */
	local: boolean;
	references: InstanceCell[];
	/** The parsed formula, also when only its text or colour can be worked out here. */
	parsed?: VisioFormulaAst;
	/** The formula measures the shape's text (TEXTWIDTH, TEXTHEIGHT). */
	text?: boolean;
	/**
	 * The formula measures the shape's text and no measurer was given: the cache is kept and the
	 * text size pass that follows the edit measures it (see `edit-text-size.ts`).
	 */
	deferText?: boolean;
}

export interface InstanceCacheWrite {
	/** The sheet the cell belongs to: the instance, or a sub-shape of a group instance. */
	sheet: InstanceSheet;
	cell: InstanceCell;
	value: number;
	/** The value is a length in inches. */
	length: boolean;
	/** The cell holds this text or colour, and `value` is no number. */
	plain?: string;
}

/** What to store in `V` for a refreshed cache. */
export const cacheText = ({ plain, value }: Pick<InstanceCacheWrite, 'plain' | 'value'>): string =>
	plain ?? String(Object.is(value, -0) ? 0 : value);

/**
 * The inherited caches that change when `overrides` become local values of the instance. Only
 * what master geometry normally uses is evaluated: arithmetic, comparisons, IF, MIN, MAX and the
 * like over cells of the same shape and, in a group instance, of its other sub-shapes
 * (`Sheet.5!Width`). A drawn cell (transform, text block, geometry, connection
 * point, formatting) that depends on anything else refuses the edit.
 */
export function recalculateInstanceCaches(
	target: InstanceSheet | InstanceScope,
	changed: ReadonlyMap<InstanceCell, number>,
	check: () => void,
	/** Cells that become local values too when they would otherwise follow a changed cell. */
	pins: ReadonlyMap<InstanceCell, number> = new Map(),
	/**
	 * The shape's text was edited: cells that measure it are computed again with these extents,
	 * and so is everything that follows from them.
	 */
	text?: NonNullable<VisioFormulaLimits['text']>,
	/**
	 * Without a measurer: cells that measure the shape's own text keep their saved value, to be
	 * measured by the text size pass that follows the edit, instead of refusing it.
	 */
	keepTextSize = false,
	/** Cells that take a text or a colour, which other cells may follow. */
	plains: ReadonlyMap<InstanceCell, VisioPlainValue> = new Map(),
	/**
	 * The units that changed cells take instead of those they have; `undefined` for a bare number,
	 * `?` for one whose unit is not known.
	 */
	units: ReadonlyMap<InstanceCell, string | undefined> = new Map(),
): { writes: InstanceCacheWrite[]; pinned: ReadonlyMap<InstanceCell, number> } {
	const scope = 'sheets' in target ? target : singleScope(target);
	const overrides = new Map(changed);
	const pinned = new Map<InstanceCell, number>();
	const dependencies = new Map<InstanceCell, Dependencies | undefined>();
	/** What the formula reads on the shapes of this scope without naming the cell. */
	const unnamedInputs = (
		cell: InstanceCell,
		source: string,
		find: (name: string, shapeId: string) => InstanceCell[],
	): InstanceCell[] => {
		const unnamed = visioPointGlueTarget(source) ? undefined : unnamedReads(source);
		if (!unnamed) return [];
		const ids = [...sheetsNamed(source)];
		const named = ids.flatMap((id) => find('PinX', id)).filter((pin) => scope.cells.includes(pin));
		const own = new Set([scope.owner(cell), ...named.map((pin) => scope.owner(pin))]);
		const frames = framesBetween(
			[...own].map(({ instance }) => instance),
			named.length < ids.length,
		);
		return scope.sheets.flatMap((sheet) => {
			const reads = own.has(sheet) ? unnamed.known : unnamed.around;
			return frames.has(sheet.instance)
				? sheet.cells.filter((item) => item !== cell && readsOne(reads, item.names))
				: [];
		});
	};
	const dependenciesOf = (cell: InstanceCell): Dependencies | undefined => {
		if (dependencies.has(cell)) return dependencies.get(cell);
		const source = effectiveFormula(cell);
		let result: Dependencies | undefined;
		if (source) {
			const own = attribute(cell.local, 'F');
			const local = !!cell.local && own !== undefined && own !== 'Inh';
			const found = (name: string, shapeId?: string) => {
				const item = scope.resolve(cell, name, shapeId, local);
				return item ? [item] : [];
			};
			// Every name the text mentions, also inside strings: INDIRECT("Width") reads Width.
			const mentioned = () =>
				[...source.matchAll(/(?:\bSheet\.(\d+)!)?([A-Za-z_][A-Za-z_0-9.]*)/g)].flatMap((match) =>
					found(match[2]!, match[1]),
				);
			try {
				const ast = scope.follow?.parse(cell, source, local) ?? parseVisioFormula(source);
				const analysis = analyzeVisioFormula(ast);
				let sized = analysis.dynamic && (text || keepTextSize) ? textSizeFormula(ast) : undefined;
				// The text size pass works out a shape by itself.
				if (scope.follow && sized?.references.some(({ shapeId }) => shapeId !== undefined))
					sized = undefined;
				const inputs = () => analysis.references.flatMap((ref) => found(ref.cell, ref.shapeId));
				// A formula with functions this editor cannot follow is never evaluated.
				result = sized
					? {
							ast,
							local,
							...(text ? { text: true } : { deferText: true }),
							references: sized.references.flatMap((ref) => found(ref.cell, ref.shapeId)),
						}
					: analysis.dynamic
						? // Beside the names: what a theme function reads, the Quick Style cells.
							{
								local,
								references: [...mentioned(), ...(scope.follow ? inputs() : [])],
								parsed: ast,
							}
						: {
								parsed: ast,
								ast,
								local,
								references: inputs(),
							};
			} catch {
				result = { local, references: mentioned() };
			}
			if (scope.follow) result.references.push(...unnamedInputs(cell, source, found));
		}
		dependencies.set(cell, result);
		return result;
	};
	// Walk outwards from the inputs. This also reaches every member of a cycle
	// fed by a changed dimension, independent of the order of its XML cells.
	const affected = new Set([...overrides.keys(), ...plains.keys()]);
	const readers = new Map<InstanceCell, Set<InstanceCell>>();
	for (const cell of scope.cells) {
		check();
		if (overrides.has(cell) || plains.has(cell)) continue;
		const own = dependenciesOf(cell);
		if (!own) continue;
		if (own.text) affected.add(cell);
		for (const input of own.references) {
			let dependents = readers.get(input);
			if (!dependents) readers.set(input, (dependents = new Set()));
			dependents.add(cell);
		}
	}
	for (const cell of affected) {
		check();
		for (const reader of readers.get(cell) ?? []) affected.add(reader);
	}
	scope.follow?.settle(affected, new Set([...overrides.keys(), ...plains.keys()]), (cell) => {
		const own = dependenciesOf(cell);
		return own && { ast: own.parsed ?? own.ast, local: own.local };
	});
	for (const [cell, value] of pins) {
		if (overrides.has(cell) || !affected.has(cell)) continue;
		overrides.set(cell, value);
		pinned.set(cell, value);
	}
	const values = new Map<InstanceCell, VisioFormulaValue>();
	const evaluating = new Set<InstanceCell>();
	let steps = 200_000;
	const cached = (cell: InstanceCell): VisioFormulaValue => {
		const node = effectiveNode(cell);
		if (!node || node.hasAttribute('E')) throw new Unevaluable();
		try {
			const value = visioFormulaCachedValue(attribute(node, 'V') ?? '', attribute(node, 'U'));
			const unit = expectedUnit(cell) ?? untaggedLength(cell);
			return value.unit === 'scalar' && unit && unit !== 'scalar' ? { ...value, unit } : value;
		} catch {
			throw new Unevaluable();
		}
	};
	// Cells whose value used a saved text extent (see `deferText`): their own caches stay as saved.
	const tainted = new Set<InstanceCell>();
	let sawDeferred = false;
	const evaluate = (cell: InstanceCell): VisioFormulaValue => {
		const outer = sawDeferred;
		sawDeferred = false;
		try {
			const result = evaluateCell(cell);
			if (sawDeferred) tainted.add(cell);
			return result;
		} finally {
			sawDeferred = sawDeferred || outer;
		}
	};
	const onStep = () => {
		if (--steps < 0)
			fail('LIMIT_FORMULA_STEPS', 'ShapeSheet dependency evaluation limit exceeded.');
	};
	const isFlag = (reference: VisioFormulaReference) =>
		reference.shapeId === undefined && /^(true|false)$/i.test(reference.cell);
	const plainValues = new Map(plains);
	let plainText = 0;
	/** The text or colour a cell holds after the edit; `undefined` for a number. */
	const plainOf = (cell: InstanceCell): VisioPlainValue | undefined => {
		const saved = plainValues.get(cell) ?? savedPlainValue(effectiveNode(cell));
		const override = overrides.get(cell);
		if (override !== undefined)
			return saved?.kind === 'color' ? { kind: 'color', value: String(override) } : undefined;
		if (!saved || plainValues.has(cell) || !affected.has(cell)) return saved;
		const own = dependenciesOf(cell);
		if (!own?.parsed || evaluating.has(cell)) throw new Unevaluable();
		if (evaluating.size >= 128)
			fail('LIMIT_FORMULA_STEPS', 'The stencil formula dependency chain is too deep.');
		evaluating.add(cell);
		try {
			const read = (reference: VisioFormulaReference) =>
				scope.resolve(cell, reference.cell, reference.shapeId, own.local);
			const result = evaluatePlainFormula(
				own.parsed,
				(reference) => {
					if (isFlag(reference))
						return { value: Number(/^true$/i.test(reference.cell)), unit: 'scalar' };
					const input = read(reference);
					if (!input) throw new Unevaluable();
					return evaluate(input);
				},
				(reference) => {
					const input = isFlag(reference) ? undefined : read(reference);
					return input && plainOf(input);
				},
				{
					bareLengths: true,
					cellText: (reference) => cellText(cell, own.local, reference),
					onStep,
				},
				saved.kind === 'color',
			);
			if (result?.kind !== saved.kind || (plainText += result.value.length) > MAX_PLAIN_TEXT)
				throw new Unevaluable();
			plainValues.set(cell, result);
			return result;
		} catch (error) {
			if (error instanceof Error && error.name === 'VisioFormulaError') throw new Unevaluable();
			throw error;
		} finally {
			evaluating.delete(cell);
		}
	};
	/** How a cell that holds text, a colour or TRUE reads as text; undefined for a number. */
	const cellText = (from: InstanceCell, local: boolean, reference: VisioFormulaReference) => {
		if (isFlag(reference)) return undefined;
		const cell = scope.resolve(from, reference.cell, reference.shapeId, local);
		const value = cell && plainOf(cell);
		if (value) return plainValueText(value);
		const unit = cell && (units.has(cell) ? units.get(cell) : attribute(effectiveNode(cell), 'U'));
		if (unit === '?') throw new Unevaluable();
		if (!cell || unit !== 'BOOL') return undefined;
		return evaluate(cell).value ? 'TRUE' : 'FALSE';
	};
	/** A value as a cell will hold it that takes any unit. */
	const typed = (value: number, unit: string | undefined): VisioFormulaValue => {
		try {
			return visioFormulaCachedValue(String(value), unit === '?' ? undefined : unit);
		} catch {
			throw new Unevaluable();
		}
	};
	const evaluateCell = (cell: InstanceCell): VisioFormulaValue => {
		check();
		if (--steps < 0)
			fail('LIMIT_FORMULA_STEPS', 'ShapeSheet dependency evaluation limit exceeded.');
		const override = overrides.get(cell);
		if (override !== undefined) {
			if (units.has(cell)) return typed(override, units.get(cell));
			return { value: override, unit: expectedUnit(cell) ?? 'scalar' };
		}
		const known = values.get(cell);
		if (known) {
			if (tainted.has(cell)) sawDeferred = true;
			return known;
		}
		if (!affected.has(cell)) return cached(cell);
		const own = dependenciesOf(cell);
		// Without a measurer the saved text extent stays; the text size pass measures it afterwards.
		if (own?.deferText) {
			sawDeferred = true;
			if (scope.follow) {
				const { instance } = scope.owner(cell);
				deferTextSize(instance, attribute(instance, 'ID')!);
			}
			return cached(cell);
		}
		const ast = own?.ast;
		if (!ast || evaluating.has(cell)) throw new Unevaluable();
		if (evaluating.size >= 128)
			fail('LIMIT_FORMULA_STEPS', 'The stencil formula dependency chain is too deep.');
		evaluating.add(cell);
		let result: VisioFormulaValue;
		try {
			result = evaluateVisioFormula(
				ast,
				(reference) => {
					const name = reference.cell.toLowerCase();
					if (reference.shapeId === undefined && (name === 'true' || name === 'false'))
						return { value: Number(name === 'true'), unit: 'scalar' };
					// A sheet outside the instance (the page, another shape) is never evaluated.
					const read = scope.resolve(cell, name, reference.shapeId, own!.local);
					if (!read) throw new Unevaluable();
					return evaluate(read);
				},
				{
					bareLengths: true,
					cellText: (reference) => cellText(cell, own!.local, reference),
					onStep,
					...(text ? { text } : {}),
				},
			);
		} catch (error) {
			if (error instanceof Error && error.name === 'VisioFormulaError') throw new Unevaluable();
			throw error;
		} finally {
			evaluating.delete(cell);
		}
		const unit = expectedUnit(cell);
		if (unit && result.unit === 'scalar' && unit !== 'scalar') result = { ...result, unit };
		if (
			(unit && result.unit !== unit) ||
			!Number.isFinite(result.value) ||
			Math.abs(result.value) > 1e9
		)
			throw new Unevaluable();
		values.set(cell, result);
		return result;
	};
	const strict = plains.size > 0 || !!scope.follow;
	const keep = (cell: InstanceCell) => {
		// What a menu command does is worked out when it is chosen: it has no value to be out of date.
		if (cell.section?.name === 'Actions' && cell.name === 'Action') return;
		keepStaleCell(scope.owner(cell).instance, (cell.local ?? cell.inherited)!);
	};
	// A point, an angle or a path of the shape itself follows cells its formula does not name.
	if (!scope.follow)
		for (const cell of scope.cells) {
			if (affected.has(cell)) continue;
			const source = effectiveFormula(cell);
			if (!source) continue;
			const own = attribute(cell.local, 'F');
			const local = own !== undefined && own !== 'Inh';
			const inputs = unnamedInputs(cell, source, (name, shapeId) => {
				const item = scope.resolve(cell, name, shapeId, local);
				return item ? [item] : [];
			});
			if (inputs.some((input) => affected.has(input))) keep(cell);
		}
	const writes: InstanceCacheWrite[] = [];
	for (const cell of scope.cells) {
		if (overrides.has(cell) || plains.has(cell) || !affected.has(cell)) continue;
		const saved = effectiveFormula(cell) && savedPlainValue(effectiveNode(cell));
		if (saved) {
			let plain: string | undefined;
			try {
				plain = plainOf(cell)?.value;
			} catch (error) {
				if (!(error instanceof Unevaluable)) throw error;
			}
			if (plain === saved.value) continue;
			if (plain !== undefined && cell.section?.name !== 'Field') {
				writes.push({ sheet: scope.owner(cell), cell, value: NaN, length: false, plain });
				continue;
			}
			if (cell.section && PASSIVE.has(cell.section.name) && !strict && !units.size) {
				keep(cell);
				continue;
			}
			fail(
				'EDIT_UNSUPPORTED_DEPENDENCY',
				cell.section?.name === 'Field'
					? 'A text field of the shape shows this value; it cannot be written again here.'
					: `The shape computes ${cell.names[0]} with a formula this editor cannot evaluate.`,
			);
		}
		let value: number;
		let length: boolean;
		try {
			sawDeferred = false;
			const result = evaluate(cell);
			value = result.value;
			length = result.unit === 'length';
			// A data cell worked out from a saved text extent keeps the cache it has.
			if (tainted.has(cell) && cell.section && PASSIVE.has(cell.section.name)) continue;
		} catch (error) {
			if (!(error instanceof Unevaluable)) throw error;
			if (cell.section && PASSIVE.has(cell.section.name) && !strict) {
				keep(cell);
				continue;
			}
			fail(
				'EDIT_UNSUPPORTED_DEPENDENCY',
				`The shape computes ${cell.names[0]} with a formula this editor cannot evaluate.`,
			);
		}
		let previous: number | undefined;
		try {
			previous = cached(cell).value;
		} catch {
			previous = undefined;
		}
		if (
			previous === undefined ||
			Math.abs(previous - value) > 1e-12 * Math.max(1, Math.abs(previous), Math.abs(value))
		)
			writes.push({ sheet: scope.owner(cell), cell, value, length });
	}
	return { writes, pinned };
}

/**
 * Whether a cell's effective formula is one this editor may replace with a local value, or with
 * `replacement` (a control handle's, which keeps the limits of its `BOUND`).
 */
export function assertOverridable(
	cell: InstanceCell | undefined,
	what: string,
	replacement = '',
): void {
	if (!cell) return;
	const node = effectiveNode(cell);
	if (node?.hasAttribute('E')) fail('UNSUPPORTED_INSTANCE_EDIT', `${what} has an error value.`);
	const source = effectiveFormula(cell);
	if (!source) return;
	const keepsLimits = /^\s*BOUND\(/i.test(replacement);
	let guarded: boolean;
	try {
		const analysis = analyzeVisioFormula(source);
		// A constant in place of BOUND would leave its limits.
		// and one in place of SETATREF would never reach the cell it names (`edit-instance-formula.ts`).
		guarded =
			analysis.guarded ||
			(analysis.bounded && !keepsLimits) ||
			(!replacement && analysis.dynamicCalls.some((name) => name.startsWith('SETATREF')));
	} catch {
		guarded = (keepsLimits ? /\bGUARD\s*\(/i : /\b(?:GUARD|BOUND|SETATREF)\s*\(/i).test(source);
	}
	if (guarded)
		fail(
			'EDIT_PROTECTED_CELL',
			`${what} is protected by its own formula (GUARD, BOUND or SETATREF).`,
		);
}
