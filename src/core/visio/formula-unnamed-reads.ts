import { SPELLED } from './edit-formatting-lookups';
import { isClassifiedVisioFunction } from './formula-analyze';

// What a formula reads on the sheets it names, beside the cells it spells out. Visio 16 works
// `PAR(PNT(Sheet.1!Width,0))` out again when Sheet.1 turns, `PATHLENGTH(Sheet.1!Geometry1.Path)`
// when its width changes and `TEXTWIDTH(Sheet.1!TheText)` when its font does. `DEPENDSON`,
// `FORMULAEXISTS`, `LOCALFORMULAEXISTS`, `CELLISTHEMED` and events follow only what they name.

/** The frame of a shape: an angle taken into or out of it follows the first three, a point all. */
const TURN = ['Angle', 'FlipX', 'FlipY'];
const FRAME = [...TURN, 'PinX', 'PinY', 'LocPinX', 'LocPinY'];
const OUTLINE = ['Width', 'Height'];
const IS_TURN = /^(angle|flip[xy])$/;
const IS_FRAME = /^(pin[xy]|locpin[xy]|angle|flip[xy])$/;
const IS_OUTLINE = /^(width|height|geometry\d+\.(?!no[a-z]+$).+)$/;
const IS_TEXT =
	/^(thetext$|char\.|para\.|character\.|paragraph\.|tabs\.|(left|right|top|bottom)margin$|defaulttabstop$)/;

const TURNS = /^ANGLETO(LOC|PAR)$/;
const FRAMES = /^(PAR|LOC|LOCTOLOC|LOCTOPAR)$/;
const OUTLINES = /^(PATHLENGTH|POINTALONGPATH|ANGLEALONGPATH|PATHSEGMENT|NEARESTPOINTONPATH)$/;
const TEXTS = /^(TEXTWIDTH|TEXTHEIGHT|SHAPETEXT)$/;
/** They work out a formula, or an address, that is written elsewhere. */
const COMPUTED = /^(EVALCELL|EVALTEXT|INDIRECT)$/;
/** The argument of a call that is one cell, also of a shape that is looked up. */
const ONE_CELL = /^(?:\s*(?:CONTAINER|LIST)SHEETREF\([\w\s",]*\)\s*!)?[\w.!\s]+\)/i;
const NAMED =
	/^(SHEETREF|HASCATEGORY|(LOCAL)?FORMULAEXISTS|CELLISTHEMED|_XFTRIGGER|_WALKGLUE|STRSAME)$/;
const UNKNOWN = /^(CALLOUTTARGET|MEMBERSHEETREF|PARENT|REF)$/;

type Reads = (cell: string) => boolean;
export interface UnnamedReads {
	/** Whether the formula may read this cell (in lower case) of a sheet it names. */
	named: Reads;
	/** The same, leaving out a function that is not known here: it may also read nothing more. */
	known: Reads;
	/** Whether it may read this cell of a shape around one it names. */
	around: Reads;
	/** The cells by name, as far as they can be listed. */
	cells: readonly string[];
}

/** `undefined` for a formula that reads only the cells it spells out. */
export function unnamedReads(formula: string): UnnamedReads | undefined {
	let turn = false;
	let frame = false;
	let outline = false;
	let text = false;
	let computed = false;
	let unknown = false;
	const addressed = new Set<string>();
	for (const match of formula.matchAll(/\b([A-Za-z_]\w*)\s*\(/g)) {
		const name = match[1]!.toUpperCase();
		if (TURNS.test(name)) turn = true;
		else if (FRAMES.test(name)) frame = true;
		else if (OUTLINES.test(name)) outline = true;
		else if (TEXTS.test(name)) text = true;
		else if (COMPUTED.test(name)) {
			const end = match.index + match[0].length;
			const rest = formula.slice(end, end + 300);
			const address = /^\s*"(?:Sheet\.\d+!)?([\w.]+)"\s*\)/i.exec(rest)?.[1];
			if (name === 'INDIRECT' && address) addressed.add(address.toLowerCase());
			// `EVALCELL(cell)` without arguments for the formula of the cell is the value of the cell.
			else computed ||= name !== 'EVALCELL' || !ONE_CELL.test(rest);
		} else if (
			UNKNOWN.test(name) ||
			!(isClassifiedVisioFunction(name) || SPELLED.test(name) || NAMED.test(name))
		)
			unknown = true;
	}
	if (!(turn || frame || outline || text || computed || unknown || addressed.size))
		return undefined;
	const around: Reads = (cell) => (turn && IS_TURN.test(cell)) || (frame && IS_FRAME.test(cell));
	const known: Reads = (cell) =>
		computed ||
		addressed.has(cell) ||
		around(cell) ||
		(outline && IS_OUTLINE.test(cell)) ||
		(text && IS_TEXT.test(cell));
	return {
		known,
		named: unknown ? () => true : known,
		around,
		cells: [...(frame ? FRAME : turn ? TURN : []), ...(outline ? OUTLINE : [])],
	};
}

/** The IDs after `Sheet.` in the text of a formula. */
export const sheetsNamed = (formula: string): ReadonlySet<string> =>
	new Set([...formula.matchAll(/\bSheet\.(\d+)\s*!/gi)].map((match) => match[1]!));

/** Whether `reads` takes in one of `cells`. */
export const readsOne = (
	reads: Reads | undefined,
	cells: Iterable<string> | undefined,
): boolean => {
	if (reads && cells) for (const cell of cells) if (reads(cell)) return true;
	return false;
};

/**
 * The shapes whose frames lie between `shapes`: themselves and what is around them, up to a shape
 * that holds them all. Another shape that is elsewhere (`apart`) has none in common with them.
 */
export function framesBetween(shapes: readonly Element[], apart = false): ReadonlySet<Element> {
	const all = new Set(shapes);
	const around = new Map<Element, number>();
	for (const shape of all)
		for (let node = shape.parentNode as Element | null; node; node = node.parentNode as Element)
			if (node.localName === 'Shape') around.set(node, (around.get(node) ?? 0) + 1);
	const result = new Set(all);
	for (const [node, count] of around) if (apart || count < all.size) result.add(node);
	return result;
}
