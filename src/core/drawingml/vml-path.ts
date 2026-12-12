import { visualToParametric } from '../geometry/ooxml-arc';
import type { DrawingPath, DrawingPathCommand } from './types';
import { vmlOperands, type VmlPathSpace } from './vml-guides';

const degrees = 180 / Math.PI;
const arity = new Map([
	['m', 2],
	['l', 2],
	['t', 2],
	['r', 2],
	['c', 6],
	['v', 6],
	['at', 8],
	['ar', 8],
	['wa', 8],
	['wr', 8],
	['ae', 6],
	['al', 6],
	['qx', 2],
	['qy', 2],
	['qb', 2],
]);

/** Decode the path in local coordinates. Office uses omitted comma-separated
 * operands for zero, and can concatenate commands without separators. An
 * unrecognised command or an unresolved guide leaves the original untouched. */
export function vmlDrawingPaths(input: string, space: VmlPathSpace): DrawingPath[] | undefined {
	const { width, height, left = 0, top = 0 } = space;
	if (
		!input ||
		input.length > 1_048_576 ||
		!(width > 0 && height > 0) ||
		![width, height, left, top].every(Number.isFinite)
	)
		return;
	const operand = vmlOperands(space);
	const result: DrawingPath[] = [];
	let commands: DrawingPathCommand[] = [];
	let x = 0,
		y = 0,
		startX = 0,
		startY = 0;
	let noFill = false,
		noStroke = false;
	const move = (px: number, py: number, newPath = false) => {
		const begin = newPath || !commands.length;
		if (begin) {
			startX = px;
			startY = py;
		}
		commands.push({ op: begin ? 'M' : 'L', x: px - left, y: py - top });
		x = px;
		y = py;
	};
	const finish = () => {
		if (commands.length > 1)
			result.push({
				width,
				height,
				commands,
				...(noFill && { fill: 'none' }),
				...(noStroke && { stroke: false }),
			});
		commands = [];
		noFill = noStroke = false;
		x = y = startX = startY = 0;
	};
	const arc = (
		cx: number,
		cy: number,
		rx: number,
		ry: number,
		angle: number,
		sweep: number,
		begin: boolean,
	) => {
		if (!(rx > 0 && ry > 0)) return false;
		const point = (deg: number) => {
			const theta = visualToParametric(deg / degrees, rx, ry);
			return { x: cx + rx * Math.cos(theta), y: cy + ry * Math.sin(theta) };
		};
		const start = point(angle);
		if (begin || !commands.length || Math.hypot(start.x - x, start.y - y) > 1e-7)
			move(start.x, start.y, begin);
		if (!sweep) return true;
		commands.push({ op: 'A', wR: rx, hR: ry, startAngle: angle, swingAngle: sweep });
		({ x, y } = point(angle + sweep));
		return true;
	};
	let count = 0;
	function draw(op: string, args: number[]): boolean {
		if (args.length === 0) {
			if (op === 'e') finish();
			else if (op === 'nf') noFill = true;
			else if (op === 'ns') noStroke = true;
			else if (op === 'x' && commands.length) {
				commands.push({ op: 'Z' });
				x = startX;
				y = startY;
			} else return false;
			return true;
		}
		const step = arity.get(op);
		if (!step || args.length % step || (op === 'qb' && args.length < 4)) return false;
		for (let i = 0; i < args.length; i += step) {
			if (++count > 65536) return false;
			const a = args[i]!,
				b = args[i + 1]!,
				c = args[i + 2]!,
				d = args[i + 3]!;
			const f = args[i + 4]!,
				g = args[i + 5]!;
			switch (op) {
				case 'm':
				case 'l':
					move(a, b, op === 'm' && i === 0);
					break;
				case 't':
				case 'r':
					move(x + a, y + b, op === 't' && i === 0);
					break;
				case 'c':
				case 'v': {
					const dx = op === 'v' ? x : 0,
						dy = op === 'v' ? y : 0;
					if (!commands.length) move(x, y, true);
					x = dx + f;
					y = dy + g;
					commands.push({
						op: 'C',
						x1: dx + a - left,
						y1: dy + b - top,
						x2: dx + c - left,
						y2: dy + d - top,
						x: x - left,
						y: y - top,
					});
					break;
				}
				case 'qb': {
					if (!commands.length) move(x, y, true);
					const last = i + 4 === args.length;
					x = last ? c : (a + c) / 2;
					y = last ? d : (b + d) / 2;
					commands.push({ op: 'Q', x1: a - left, y1: b - top, x: x - left, y: y - top });
					if (last) i += 2;
					break;
				}
				case 'qx':
				case 'qy': {
					const horizontal = (op === 'qx') === (i % 4 === 0);
					const dx = a - x,
						dy = b - y;
					if (!dx || !dy) {
						move(a, b);
						break;
					}
					const angle = horizontal ? (dy > 0 ? -90 : 90) : dx > 0 ? 180 : 0;
					const sweep = (horizontal ? 90 : -90) * Math.sign(dx * dy);
					arc(
						horizontal ? x : a,
						horizontal ? b : y,
						Math.abs(dx),
						Math.abs(dy),
						angle,
						sweep,
						false,
					);
					x = a;
					y = b;
					break;
				}
				case 'al':
				case 'ae':
					if (!arc(a, b, Math.abs(c), Math.abs(d), f / 65536, (g - f) / 65536, op === 'al'))
						return false;
					break;
				default: {
					const cx = (a + c) / 2,
						cy = (b + d) / 2;
					const start = Math.atan2(g - cy, f - cx) * degrees;
					const end = Math.atan2(args[i + 7]! - cy, args[i + 6]! - cx) * degrees;
					const clockwise = (end - start + 360) % 360;
					const sweep = op[0] === 'w' ? clockwise || 360 : clockwise - 360;
					if (!arc(cx, cy, Math.abs(c - a) / 2, Math.abs(d - b) / 2, start, sweep, op[1] === 'r'))
						return false;
				}
			}
		}
		return true;
	}
	const tokens =
		/\s+|nf|ns|ae|al|at|ar|wa|wr|qx|qy|qb|[a-z]|[@#]\d+|[+-]?(?:\d+(?:\.\d*)?|\.\d+)|,/iy;
	let op = '';
	let args: number[] = [];
	let comma = false;
	while (tokens.lastIndex < input.length) {
		const token = tokens.exec(input)?.[0];
		if (!token) return;
		if (/^\s/u.test(token)) continue;
		if (/^[a-z]/i.test(token)) {
			if (comma) args.push(0);
			if (op && !draw(op, args)) return;
			op = token.toLowerCase();
			args = [];
		} else if (!op) return;
		else if (token === ',') {
			if (!args.length || comma) args.push(0);
		} else {
			const value = operand(token);
			if (!Number.isFinite(value) || Math.abs(value) > Number.MAX_SAFE_INTEGER) return;
			args.push(value);
		}
		comma = token === ',';
	}
	if (comma) args.push(0);
	if (!op || !draw(op, args)) return;
	finish();
	return result.length ? result : undefined;
}
