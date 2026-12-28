import { formulaCacheFull, MAX_FORMULA } from './formula-cache';
import { DEFAULTS, fail, type VisioPackageLimits } from './package-common';

/**
 * Measured heap the read's model keeps for a shape (its cells, style and an outline of a few
 * segments), each further geometry command, text run, character and paragraph.
 */
export const MODEL_HEAP = {
	shape: 3072,
	geometry: 16,
	run: 200,
	paint: 64,
	char: 2,
	paragraph: 200,
} as const;
/** Heap a read may take however small its file (see `maxXmlHeapPerInputByte`). */
const SMALL_FILE_BUDGET = 64 * 1024 * 1024;
/**
 * What an edit needs of its memory budget, times the XML of a read of the same drawing. Moving,
 * sizing, formatting and typing work on the parsed parts themselves; an edit that copies pages or
 * reads its result again takes more and is refused where that does not fit.
 */
export const EDIT_HEAP_READS = 1.5;
/** The fewest ShapeSheet cells an edit may index, whatever its memory budget. */
export const EDIT_MIN_CELLS = 100_000;
/** What the budget has to hold for each cell an edit follows: its XML, and its index entry. */
const BYTES_PER_CELL = 1200;
/**
 * The cells an edit is sure to follow in each millisecond it may take: 60 measured for pages of
 * stencil shapes and glued connectors on a computer busy with other work.
 */
const CELLS_PER_MS = 40;
/**
 * A host that gives an edit gigabytes may follow a cell for each 6,400 bytes, however long that
 * takes: it was always allowed to, and the deadline still ends an edit that takes too long.
 */
const LARGE_BUDGET_BYTES_PER_CELL = 6400;
/**
 * The ShapeSheet cells an edit indexes at most (`maxCells` of its dependency index). The index
 * keeps an entry of about 400 bytes for each cell with a formula, and for the others only those of
 * the shapes an edit reaches (`edit-cell-index.ts`), so the XML of the cells is what costs memory.
 */
export function editMaxCells(limit: number = DEFAULTS.maxXmlHeapBytes): number {
	return Math.max(EDIT_MIN_CELLS, Math.floor(limit / BYTES_PER_CELL));
}
/**
 * The effective cells of master instances one proof may build for these pages; it may look at twice
 * as many, since what a cell reads counts too. A glued stencil shape takes about four for each cell
 * of its own and up to three for each of its master, so more is left for a page only as it holds
 * more: a small one that multiplies a large master stays with the fewest. The most take about four
 * seconds and 200 MB.
 */
export function editMasterWork(pages: Iterable<Element>): number {
	let cells = 0;
	for (const page of pages) cells += editCellCount(page);
	return Math.min(4_000_000, Math.max(100_000, 32 * cells));
}
/**
 * The budget of the read or edit these limits belong to. It rides on the limits object, so every
 * package an operation opens (an edit re-reads its output, a nested read follows an edit) shares
 * it through the limits it is already given.
 */
const MEMORY: unique symbol = Symbol('Visio operation memory');
type OperationLimits = Partial<VisioPackageLimits> & { [MEMORY]?: VisioMemoryBudget };

/**
 * The estimated heap one read or edit holds at once: the parsed XML of every package it has open
 * and the model a read builds. A step that settles gives back what it charged ({@link scope}),
 * since what it read is no longer referenced; the limit allows for garbage that is not yet
 * collected (`PEAK_HEAP_PER_BUDGET_BYTE`).
 */
export class VisioMemoryBudget {
	used = 0;
	constructor(
		readonly limit: number,
		private readonly message: string,
	) {}
	charge(bytes: number): void {
		if ((this.used += bytes) > this.limit) this.refuse();
	}
	/** Throws the error that says why the operation does not fit. */
	refuse(): never {
		return fail('LIMIT_XML_MEMORY', this.message);
	}
	/** Runs a step that returns no parts or model, and gives back what it charged once it settles. */
	async scope<T>(run: () => Promise<T>): Promise<T> {
		const mark = this.used;
		try {
			return await run();
		} finally {
			this.used = Math.min(this.used, mark);
		}
	}
}

function createBudget(
	options: Partial<VisioPackageLimits> | undefined,
	inputBytes: number,
	purpose: 'open' | 'edit',
): VisioMemoryBudget {
	const limits = { ...DEFAULTS, ...options };
	// A small file cannot open into a large heap. An edit's own output may outgrow its input (an
	// org chart built from a template), so only the host's limit bounds it.
	const scaled =
		purpose === 'edit'
			? Infinity
			: Math.max(SMALL_FILE_BUDGET, inputBytes * limits.maxXmlHeapPerInputByte);
	const limit = Math.min(limits.maxXmlHeapBytes, scaled);
	const mb = Math.round(limit / 1048576);
	const message =
		limit < limits.maxXmlHeapBytes
			? `This ${Math.ceil(inputBytes / 1024)} KB drawing would need more than ${mb} MB of memory to ${purpose}, far more than drawings of its size need.`
			: `This drawing would need more than ${mb} MB of memory to ${purpose}, more than this viewer allows.`;
	return new VisioMemoryBudget(limit, message);
}

/** `limits` with the budget of a new operation on a file of `inputBytes`, unless they have one. */
export function withOperationMemory(
	limits: Partial<VisioPackageLimits> | undefined,
	inputBytes: number,
	purpose: 'open' | 'edit',
): Partial<VisioPackageLimits> {
	const own: OperationLimits | undefined = limits;
	if (own?.[MEMORY]) return own;
	const next: OperationLimits = { ...own, [MEMORY]: createBudget(limits, inputBytes, purpose) };
	return next;
}

/** The budget these limits carry, or a new one for a lone read of `inputBytes`. */
export function operationMemory(
	limits: Partial<VisioPackageLimits>,
	inputBytes: number,
): VisioMemoryBudget {
	return (limits as OperationLimits)[MEMORY] ?? createBudget(limits, inputBytes, 'open');
}

/**
 * Measured heap (Node) of what an edit keeps for its formulas: a parsed formula and each number,
 * name and operator in it, of which it has at most some 1,100; the entry of a cell that has a
 * formula; and each cell the formula names.
 */
const FORMULA = 480;
const FORMULA_TOKEN = 65;
const FORMULA_TOKENS = 1100;
const FORMULA_CELL = 240;
const FORMULA_READ = 130;
const count = (text: string, pattern: RegExp): number => text.match(pattern)?.length ?? 0;
/** Formulas an edit may keep parsed however little the drawing leaves of its budget. */
const FEW_FORMULAS = 32 * 1024 * 1024;
/**
 * The heap the formulas of an edit's dependency index take. Equal formulas share their parsed form
 * as long as the parser's cache keeps it, but each cell has its own list of what it reads.
 */
export class FormulaHeap {
	used = 0;
	readonly #limit: number;
	readonly #reads = new Map<string, number>();
	#characters = 0;
	/** Refuses what does not fit in what is left of `memory`; without one it only counts. */
	constructor(private readonly memory?: VisioMemoryBudget) {
		this.#limit = memory ? Math.max(FEW_FORMULAS, memory.limit - memory.used) : Infinity;
	}
	add(formula: string): void {
		if (formula.length > MAX_FORMULA) return;
		let reads = this.#reads.get(formula);
		if (reads === undefined) {
			if (formulaCacheFull(this.#reads.size, this.#characters)) {
				this.#reads.clear();
				this.#characters = 0;
			}
			reads = FORMULA_CELL + FORMULA_READ * count(formula, /[a-z_][\w.!]*/gi);
			this.#reads.set(formula, reads);
			this.#characters += formula.length;
			const tokens = count(formula, /[\w.!]+|[-+*/^&<=>"]/g);
			this.used += FORMULA + FORMULA_TOKEN * Math.min(FORMULA_TOKENS, tokens);
		}
		this.used += reads;
		if (this.used > this.#limit) this.memory!.refuse();
	}
}
/**
 * Why a drawing a read found too large cannot be edited here, or undefined: an edit would not fit
 * the memory `limit` allows given the XML a read of it took (`xmlHeap`) and its `formulas`, or its
 * pages hold more ShapeSheet cells (`cells`, from {@link editCellCount}) than an edit can follow in
 * that memory and in the `runtimeMs` it may take.
 */
export function editSizeRefusal(
	xmlHeap: number,
	cells: number,
	limit: number,
	runtimeMs: number = DEFAULTS.maxRuntimeMs,
	formulas = 0,
): string | undefined {
	const maxCells = Math.max(
		EDIT_MIN_CELLS,
		Math.floor(limit / LARGE_BUDGET_BYTES_PER_CELL),
		Math.min(editMaxCells(limit), runtimeMs * CELLS_PER_MS),
	);
	if (cells > maxCells)
		return `This drawing is too large to edit here: its pages hold about ${cells} ShapeSheet cells, more than the ${maxCells} an edit can follow.`;
	if (Math.max(xmlHeap * EDIT_HEAP_READS, xmlHeap + formulas) > limit)
		return `This drawing is too large to edit here: an edit would need more than ${Math.round(limit / 1048576)} MB of memory.`;
	return undefined;
}
/**
 * The cells an edit's dependency index holds for a page part, at most: every ShapeSheet cell, and
 * the eight sizing cells it derives for each shape (`LocPinX`, `TxtWidth` and the like). Adds the
 * formulas of the cells to `formulas`.
 */
export function editCellCount(root: Element, formulas?: FormulaHeap): number {
	let cells = 0;
	const pending: Node[] = [root];
	for (let node = pending.pop(); node; node = pending.pop())
		for (const item of node.childNodes) {
			if (item.nodeType !== 1) continue;
			const name = (item as Element).localName;
			if (name === 'Cell') {
				cells++;
				const formula = formulas && (item as Element).getAttribute('F');
				if (formula) formulas.add(formula);
			} else {
				if (name === 'Shape') cells += 8;
				pending.push(item);
			}
		}
	return cells;
}

/** Runs one step of the operation these limits belong to, giving back what it charged after. */
export function operationStep<T>(
	limits: Partial<VisioPackageLimits> | undefined,
	run: () => Promise<T>,
): Promise<T> {
	const memory = (limits as OperationLimits | undefined)?.[MEMORY];
	return memory ? memory.scope(run) : run();
}
