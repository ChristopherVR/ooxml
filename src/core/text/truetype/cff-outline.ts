/**
 * Glyph outlines from an OpenType `CFF ` table's Type 2 charstrings (Adobe Technical Note 5176
 * and 5177), as move, line, cubic and close commands in font units, y up. Supports both
 * name-keyed and CID-keyed (`ROS`) fonts and inlines global and local subroutines via
 * `cff-charstring.ts`. DOM-free; malformed bytes return the commands read so far, never throw.
 */
import { dictEntries, readIndex, readTopDict, ROS, type CffIndex } from './cff';
import { inlineSubroutines } from './cff-charstring';
import type { GlyphPathCommand } from './outline';

const CHAR_STRINGS = 17;
const PRIVATE = 18;
const SUBRS = 19;
const CHARSTRING_TYPE = 0xc06;
const FD_ARRAY = 0xc24;
const FD_SELECT = 0xc25;

const u16 = (table: Uint8Array, at: number) => ((table[at] ?? 0) << 8) | (table[at + 1] ?? 0);

/** Font DICT index for `glyph` in an FDSelect table (format 0 or 3). */
function selectFd(table: Uint8Array, at: number, glyph: number): number | undefined {
	const format = table[at];
	if (format === 0) return at + 1 + glyph < table.length ? table[at + 1 + glyph] : undefined;
	if (format !== 3) return undefined;
	const ranges = u16(table, at + 1);
	if (!ranges || at + 5 + ranges * 3 > table.length) return undefined;
	for (let index = 0; index < ranges; index++) {
		const entry = at + 3 + index * 3;
		const first = u16(table, entry);
		const next = u16(table, entry + 3);
		if (next <= first) return undefined;
		if (glyph >= first && glyph < next) return table[entry + 2];
	}
	return undefined;
}

/** Local Subrs INDEX referenced by a Private DICT `(size, offset)` pair, if any. */
function localSubrsFromDict(table: Uint8Array, dict: Uint8Array): CffIndex | undefined {
	const [size, at] = dictEntries(dict).find((item) => item.operator === PRIVATE)?.operands ?? [];
	if (size === undefined || at === undefined || size <= 0 || at < 0 || at + size > table.length) {
		return undefined;
	}
	const subrs = dictEntries(table.subarray(at, at + size))
		.find((item) => item.operator === SUBRS)
		?.operands.at(-1);
	return subrs !== undefined && subrs > 0 ? readIndex(table, at + subrs) : undefined;
}

function decodeFlatCharString(code: Uint8Array): GlyphPathCommand[] {
	const out: GlyphPathCommand[] = [];
	const stack: number[] = [];
	let x = 0;
	let y = 0;
	let open = false;
	let stems = 0;
	let widthConsumed = false;

	const dropWidth = (evenCount: boolean) => {
		if (widthConsumed) return;
		widthConsumed = true;
		if (evenCount ? (stack.length & 1) === 1 : (stack.length & 1) === 0) {
			stack.shift();
		}
	};
	const moveTo = (nx: number, ny: number) => {
		if (open) out.push({ t: 'Z' });
		x = nx;
		y = ny;
		open = true;
		out.push({ t: 'M', x, y });
	};
	const lineTo = (dx: number, dy: number) => {
		x += dx;
		y += dy;
		out.push({ t: 'L', x, y });
	};
	const curveTo = (
		dx1: number,
		dy1: number,
		dx2: number,
		dy2: number,
		dx3: number,
		dy3: number,
	) => {
		const x1 = x + dx1;
		const y1 = y + dy1;
		const x2 = x1 + dx2;
		const y2 = y1 + dy2;
		x = x2 + dx3;
		y = y2 + dy3;
		out.push({ t: 'C', x1, y1, x2, y2, x, y });
	};

	for (let at = 0; at < code.length;) {
		const byte = code[at++]!;
		if (byte === 28) {
			if (at + 2 > code.length) break;
			stack.push(((code[at]! << 24) | (code[at + 1]! << 16)) >> 16);
			at += 2;
			continue;
		}
		if (byte === 255) {
			if (at + 4 > code.length) break;
			const fixed =
				(code[at]! << 24) | (code[at + 1]! << 16) | (code[at + 2]! << 8) | code[at + 3]!;
			stack.push(fixed / 65536);
			at += 4;
			continue;
		}
		if (byte >= 32) {
			if (byte <= 246) stack.push(byte - 139);
			else if (byte <= 250) {
				if (at >= code.length) break;
				stack.push((byte - 247) * 256 + code[at++]! + 108);
			} else {
				if (at >= code.length) break;
				stack.push(-(byte - 251) * 256 - code[at++]! - 108);
			}
			continue;
		}

		switch (byte) {
			case 1:
			case 3:
			case 18:
			case 23:
				dropWidth(true);
				stems += stack.length >> 1;
				break;
			case 19:
			case 20:
				dropWidth(true);
				stems += stack.length >> 1;
				at += (stems + 7) >> 3;
				break;
			case 4:
				dropWidth(false);
				if (stack.length >= 1) moveTo(x, y + stack[0]!);
				break;
			case 22:
				dropWidth(false);
				if (stack.length >= 1) moveTo(x + stack[0]!, y);
				break;
			case 21:
				dropWidth(true);
				if (stack.length >= 2) moveTo(x + stack[0]!, y + stack[1]!);
				break;
			case 5:
				for (let i = 0; i + 1 < stack.length; i += 2) lineTo(stack[i]!, stack[i + 1]!);
				break;
			case 6:
			case 7: {
				let horizontal = byte === 6;
				for (const delta of stack) {
					lineTo(horizontal ? delta : 0, horizontal ? 0 : delta);
					horizontal = !horizontal;
				}
				break;
			}
			case 8:
				for (let i = 0; i + 5 < stack.length; i += 6)
					curveTo(
						stack[i]!,
						stack[i + 1]!,
						stack[i + 2]!,
						stack[i + 3]!,
						stack[i + 4]!,
						stack[i + 5]!,
					);
				break;
			case 24: {
				let i = 0;
				for (; i + 7 < stack.length; i += 6)
					curveTo(
						stack[i]!,
						stack[i + 1]!,
						stack[i + 2]!,
						stack[i + 3]!,
						stack[i + 4]!,
						stack[i + 5]!,
					);
				if (i + 1 < stack.length) lineTo(stack[i]!, stack[i + 1]!);
				break;
			}
			case 25: {
				let i = 0;
				for (; i + 7 < stack.length; i += 2) lineTo(stack[i]!, stack[i + 1]!);
				if (i + 5 < stack.length)
					curveTo(
						stack[i]!,
						stack[i + 1]!,
						stack[i + 2]!,
						stack[i + 3]!,
						stack[i + 4]!,
						stack[i + 5]!,
					);
				break;
			}
			case 26: {
				let i = 0;
				let dx1 = stack.length % 4 === 1 ? stack[i++]! : 0;
				for (; i + 3 < stack.length; i += 4) {
					curveTo(dx1, stack[i]!, stack[i + 1]!, stack[i + 2]!, 0, stack[i + 3]!);
					dx1 = 0;
				}
				break;
			}
			case 27: {
				let i = 0;
				let dy1 = stack.length % 4 === 1 ? stack[i++]! : 0;
				for (; i + 3 < stack.length; i += 4) {
					curveTo(stack[i]!, dy1, stack[i + 1]!, stack[i + 2]!, stack[i + 3]!, 0);
					dy1 = 0;
				}
				break;
			}
			case 30:
			case 31: {
				let vertical = byte === 30;
				for (let i = 0; i + 3 < stack.length; i += 4) {
					const extra = i + 5 === stack.length ? stack[i + 4]! : 0;
					if (vertical) {
						curveTo(0, stack[i]!, stack[i + 1]!, stack[i + 2]!, stack[i + 3]!, extra);
					} else {
						curveTo(stack[i]!, 0, stack[i + 1]!, stack[i + 2]!, extra, stack[i + 3]!);
					}
					vertical = !vertical;
				}
				break;
			}
			case 12: {
				const esc = code[at++];
				if (esc === 34 && stack.length >= 7) {
					curveTo(stack[0]!, 0, stack[1]!, stack[2]!, stack[3]!, 0);
					curveTo(stack[4]!, 0, stack[5]!, -stack[2]!, stack[6]!, 0);
				} else if (esc === 35 && stack.length >= 12) {
					curveTo(stack[0]!, stack[1]!, stack[2]!, stack[3]!, stack[4]!, stack[5]!);
					curveTo(stack[6]!, stack[7]!, stack[8]!, stack[9]!, stack[10]!, stack[11]!);
				} else if (esc === 36 && stack.length >= 9) {
					curveTo(stack[0]!, stack[1]!, stack[2]!, stack[3]!, stack[4]!, 0);
					curveTo(
						stack[5]!,
						0,
						stack[6]!,
						stack[7]!,
						stack[8]!,
						-(stack[1]! + stack[3]! + stack[7]!),
					);
				} else if (esc === 37 && stack.length >= 11) {
					const dx = stack[0]! + stack[2]! + stack[4]! + stack[6]! + stack[8]!;
					const dy = stack[1]! + stack[3]! + stack[5]! + stack[7]! + stack[9]!;
					const [dx6, dy6] = Math.abs(dx) > Math.abs(dy) ? [stack[10]!, -dy] : [-dx, stack[10]!];
					curveTo(stack[0]!, stack[1]!, stack[2]!, stack[3]!, stack[4]!, stack[5]!);
					curveTo(stack[6]!, stack[7]!, stack[8]!, stack[9]!, dx6, dy6);
				}
				break;
			}
			case 14:
				if (open) out.push({ t: 'Z' });
				return out;
		}
		stack.length = 0;
	}
	if (open) out.push({ t: 'Z' });
	return out;
}

/** The outline of `glyph` from a `CFF ` table in font units (y up); empty when blank or damaged. */
export function cffGlyphOutlinePath(table: Uint8Array, glyph: number): GlyphPathCommand[] {
	if (glyph < 0) return [];
	const top = readTopDict(table);
	const strings = top && readIndex(table, top.end);
	const globalSubrs = strings && readIndex(table, strings.end);
	if (!top || !globalSubrs) return [];
	const entries = dictEntries(top.dict);
	const operand = (op: number) => entries.find((item) => item.operator === op)?.operands.at(-1);
	if ((operand(CHARSTRING_TYPE) ?? 2) !== 2) return [];
	const charStringsAt = operand(CHAR_STRINGS);
	const charStrings =
		charStringsAt && charStringsAt > 0 ? readIndex(table, charStringsAt) : undefined;
	const program = charStrings?.object(glyph);
	if (!program) return [];

	let localSubrs: CffIndex | undefined;
	if (entries.some((item) => item.operator === ROS)) {
		const fdArrayAt = operand(FD_ARRAY);
		const fdSelectAt = operand(FD_SELECT);
		const fdArray = fdArrayAt && fdArrayAt > 0 ? readIndex(table, fdArrayAt) : undefined;
		const fdIndex = fdSelectAt && fdSelectAt > 0 ? selectFd(table, fdSelectAt, glyph) : undefined;
		const fdDict = fdArray && fdIndex !== undefined ? fdArray.object(fdIndex) : undefined;
		if (fdDict) localSubrs = localSubrsFromDict(table, fdDict);
	} else {
		localSubrs = localSubrsFromDict(table, top.dict);
	}

	const flat = inlineSubroutines(program, localSubrs, globalSubrs);
	return flat ? decodeFlatCharString(flat) : [];
}
