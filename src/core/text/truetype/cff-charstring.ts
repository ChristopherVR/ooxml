/**
 * Type 2 charstrings (Adobe Technical Note 5177) without their subroutines: a glyph's program with
 * every `callsubr` and `callgsubr` replaced by the bytes it runs, so a subset font needs none of
 * the font's subroutines (tens of thousands in an East Asian font). Nothing is drawn. The bytes
 * are untrusted: a program may grow to the format's own limit and no further.
 */
import type { CffIndex } from './cff';

/** The longest charstring and the deepest subroutine nesting Technical Note 5177 allows. */
const MAX_LENGTH = 65_535;
const MAX_DEPTH = 10;

const HSTEM = 1;
const VSTEM = 3;
const CALL_LOCAL = 10;
const RETURN = 11;
const ESCAPE = 12;
const ENDCHAR = 14;
const HSTEMHM = 18;
const HINTMASK = 19;
const CNTRMASK = 20;
const VSTEMHM = 23;
const CALL_GLOBAL = 29;
/** `hflex`, `flex`, `hflex1` and `flex1`: the escape operators that draw. The others compute. */
const FIRST_FLEX = 34;
const LAST_FLEX = 37;

const bias = (count: number) => (count < 1240 ? 107 : count < 33_900 ? 1131 : 32_768);

/** How many bytes the number starting with `first` takes. */
const numberLength = (first: number) =>
	first === 28 ? 3 : first === 255 ? 5 : first >= 247 ? 2 : 1;

/**
 * `program` with its subroutine calls written out; undefined when it is damaged, too long, or uses
 * what this does not follow (arithmetic operators, accented characters made of two glyphs).
 */
export function inlineSubroutines(
	program: Uint8Array,
	local: CffIndex | undefined,
	global: CffIndex | undefined,
): Uint8Array | undefined {
	const out: number[] = [];
	/** The numbers waiting for an operator: where each is in `out`, and its value. */
	const stack: { at: number; value: number }[] = [];
	let stems = 0;
	let steps = 0;
	/** True once the glyph has ended, false to go on after a `return`, undefined when it is refused. */
	const run = (code: Uint8Array, depth: number): boolean | undefined => {
		for (let at = 0; at < code.length;) {
			const byte = code[at]!;
			if (++steps > 4 * MAX_LENGTH || out.length > MAX_LENGTH) return undefined;
			if (byte === 28 || byte >= 32) {
				const length = numberLength(byte);
				if (at + length > code.length || stack.length >= 513) return undefined;
				const next = code[at + 1] ?? 0;
				const value =
					byte === 28
						? ((next << 24) | (code[at + 2]! << 16)) >> 16
						: byte <= 246
							? byte - 139
							: byte <= 250
								? (byte - 247) * 256 + next + 108
								: byte <= 254
									? -(byte - 251) * 256 - next - 108
									: NaN;
				stack.push({ at: out.length, value });
				for (let index = 0; index < length; index++) out.push(code[at + index]!);
				at += length;
				continue;
			}
			at++;
			if (byte === CALL_LOCAL || byte === CALL_GLOBAL) {
				const index = byte === CALL_LOCAL ? local : global;
				const operand = stack.pop();
				const body = index && operand && index.object(operand.value + bias(index.count));
				if (!body || depth >= MAX_DEPTH) return undefined;
				// The number is the last thing written: any operator would have cleared the stack.
				out.length = operand.at;
				const ended = run(body, depth + 1);
				if (ended !== false) return ended;
				continue;
			}
			if (byte === RETURN) return depth ? false : undefined;
			out.push(byte);
			if (byte === ENDCHAR) return stack.length < 4 ? true : undefined;
			if (byte === ESCAPE) {
				const operator = code[at++];
				if (operator === undefined || operator < FIRST_FLEX || operator > LAST_FLEX)
					return undefined;
				out.push(operator);
			} else if ([HSTEM, VSTEM, HSTEMHM, VSTEMHM, HINTMASK, CNTRMASK].includes(byte)) {
				stems += stack.length >> 1;
				if (byte === HINTMASK || byte === CNTRMASK) {
					const length = (stems + 7) >> 3;
					if (at + length > code.length) return undefined;
					for (let index = 0; index < length; index++) out.push(code[at + index]!);
					at += length;
				}
			}
			stack.length = 0;
		}
		// A subroutine may end without `return`; a glyph has to say that it ends.
		return depth ? false : undefined;
	};
	return run(program, 0) && out.length <= MAX_LENGTH ? Uint8Array.from(out) : undefined;
}
