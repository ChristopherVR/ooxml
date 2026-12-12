// ECMA-376-4 VML formula operands use 16.16 degrees, not DrawingML's
// 60,000ths. A guide can reference earlier guides and adjustment handles.
import { EMU_PER_PIXEL } from '../units/constants';

export interface VmlPathSpace {
	width: number;
	height: number;
	left?: number;
	top?: number;
	widthPx?: number;
	heightPx?: number;
	strokePx?: number;
	adjustments?: string;
	defaultAdjustments?: string;
	formulas?: readonly string[];
}

const radians = Math.PI / (180 * 65536);
const number = /^[+-]?(?:\d+(?:\.\d*)?|\.\d+)$/u;

function evaluate(op: string, [v = NaN, a = NaN, b = NaN]: number[]) {
	switch (op) {
		case 'val':
			return v;
		case 'sum':
			return v + a - b;
		case 'prod':
		case 'product':
			return Math.round((v * a) / b);
		case 'mid':
			return Math.trunc((v + a) / 2);
		case 'abs':
			return Math.abs(v);
		case 'min':
			return Math.min(v, a);
		case 'max':
			return Math.max(v, a);
		case 'if':
			return v > 0 ? a : b;
		case 'mod':
			return Math.hypot(v, a, b);
		case 'atan2':
			return Math.atan2(a, v) / radians;
		case 'sin':
			return v * Math.sin(a * radians);
		case 'cos':
			return v * Math.cos(a * radians);
		case 'tan':
			return v * Math.tan(a * radians);
		case 'cosatan2':
			return v * Math.cos(Math.atan2(b, a));
		case 'sinatan2':
			return v * Math.sin(Math.atan2(b, a));
		case 'sqrt':
			return Math.floor(Math.sqrt(v));
		case 'sumangle':
			return v + (a - b) * 65536;
		case 'ellipse':
			return b * Math.sqrt(1 - (v / a) ** 2);
		default:
			return NaN;
	}
}

export function vmlOperands(space: VmlPathSpace): (raw: string) => number {
	const { width, height, widthPx = NaN, heightPx = NaN, strokePx = 1 } = space;
	const adjustments = space.adjustments?.split(',', 256);
	const defaults = space.defaultAdjustments?.split(',', 256);
	const values: number[] = [];
	const variables = new Map([
		['width', width],
		['height', height],
		['xcenter', width / 2],
		['ycenter', height / 2],
		['pixelwidth', widthPx],
		['pixelheight', heightPx],
		['pixellinewidth', strokePx],
		['linedrawn', strokePx > 0 ? 1 : 0],
		['emuwidth', widthPx * EMU_PER_PIXEL],
		['emuheight', heightPx * EMU_PER_PIXEL],
		['emuwidth2', (widthPx * EMU_PER_PIXEL) / 2],
		['emuheight2', (heightPx * EMU_PER_PIXEL) / 2],
	]);
	const resolve = (raw: string): number => {
		if (number.test(raw)) return Number(raw);
		if (/^@\d+$/u.test(raw)) return values[Number(raw.slice(1))] ?? NaN;
		if (/^#\d+$/u.test(raw)) {
			const index = Number(raw.slice(1));
			const value = adjustments?.[index]?.trim() || defaults?.[index]?.trim();
			return value && number.test(value) ? Number(value) : NaN;
		}
		return variables.get(raw) ?? NaN;
	};
	for (const formula of space.formulas ?? []) {
		if (values.length >= 1024 || formula.length > 512) break;
		const [op, ...args] = formula.trim().toLowerCase().split(/\s+/u);
		const value = evaluate(op!, args.map(resolve));
		values.push(Number.isFinite(value) && Math.abs(value) <= Number.MAX_SAFE_INTEGER ? value : NaN);
	}
	return resolve;
}
