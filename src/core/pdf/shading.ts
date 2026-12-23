/**
 * Reads PDF shadings (Type 2 axial, Type 3 radial) and patterns (Type 1 tiling, Type 2 shading)
 * into format-neutral gradient and pattern fills for vector drawings. Mesh shadings (Types 4 to 7)
 * are read by `content-mesh.ts`.
 */
import type { PdfDocument } from './document';
import { PdfLimitError } from './filters';
import { EOF, PdfKeyword, PdfLexer } from './lexer';
import { apply, multiply, type Matrix } from './matrix';
import { isDict, isName, isNumber, PdfStream, type PdfDict, type PdfValue } from './objects';
import type { PdfGradientFill, PdfPatternFill } from './page-content';

const clampByte = (value: number) => Math.max(0, Math.min(255, Math.round(value * 255)));
const hexByte = (value: number) => clampByte(value).toString(16).padStart(2, '0');

function componentsToHex(values: number[]): string {
	if (values.length === 1) {
		const g = hexByte(values[0]!);
		return `#${g}${g}${g}`;
	}
	if (values.length === 4) {
		const [c, m, y, k] = values as [number, number, number, number];
		return `#${hexByte((1 - c) * (1 - k))}${hexByte((1 - m) * (1 - k))}${hexByte((1 - y) * (1 - k))}`;
	}
	const [r = 0, g = 0, b = 0] = values;
	return `#${hexByte(r)}${hexByte(g)}${hexByte(b)}`;
}

/** Most stitching pieces (and so colour stops) one shading function is read for. */
const MAX_PIECES = 256;
/** Deepest stitching function nesting; a function that lists itself ends here. */
const MAX_FUNCTION_DEPTH = 8;
/** Most colour components a function's C0 and C1 are read for (ISO 32000-1 allows 32 outputs). */
export const MAX_COMPONENTS = 32;

async function numberArray(
	document: PdfDocument,
	value: PdfValue | undefined,
	max: number,
): Promise<number[]> {
	const resolved = await document.resolve(value);
	if (!Array.isArray(resolved)) return [];
	const out: number[] = [];
	const count = Math.min(resolved.length, max);
	// Each entry read is charged to the document, so shared or repeated arrays cannot cost more.
	document.work.tokensLeft -= count;
	for (let i = 0; i < count; i++) {
		const n = await document.resolve(resolved[i]);
		if (isNumber(n)) out.push(n);
	}
	return out;
}

/** What a shading function holds, read once per function object and bounded in size. */
interface FunctionParams {
	type: number;
	c0: number[];
	c1: number[];
	n: number;
	domain: [number, number];
	bounds: number[];
	encode: number[];
	functions: PdfValue[];
}

export const functionDict = (resolved: PdfValue | undefined): PdfDict | undefined =>
	resolved instanceof PdfStream ? resolved.dict : isDict(resolved) ? resolved : undefined;

async function readParams(
	document: PdfDocument,
	dict: PdfDict,
): Promise<FunctionParams | undefined> {
	const type = await document.resolve(dict.get('FunctionType'));
	const domain = await numberArray(document, dict.get('Domain'), 2);
	const params: FunctionParams = {
		type: isNumber(type) ? type : -1,
		c0: [],
		c1: [],
		n: 1,
		domain: [domain[0] ?? 0, domain[1] ?? 1],
		bounds: [],
		encode: [],
		functions: [],
	};
	if (type === 2) {
		params.c0 = await numberArray(document, dict.get('C0'), MAX_COMPONENTS);
		params.c1 = await numberArray(document, dict.get('C1'), MAX_COMPONENTS);
		const nVal = await document.resolve(dict.get('N'));
		params.n = isNumber(nVal) ? nVal : 1;
		return params;
	}
	if (type === 3) {
		const funcs = await document.resolve(dict.get('Functions'));
		if (!Array.isArray(funcs) || !funcs.length) return undefined;
		params.functions = funcs.slice(0, MAX_PIECES + 1);
		params.bounds = await numberArray(document, dict.get('Bounds'), MAX_PIECES);
		params.encode = await numberArray(document, dict.get('Encode'), 2 * MAX_PIECES + 2);
		return params;
	}
	return undefined;
}

export const paramsOf = (document: PdfDocument, dict: PdfDict) =>
	document.memo('function-params', dict, () => readParams(document, dict));

export async function evalFunction(
	document: PdfDocument,
	fnValue: PdfValue | undefined,
	t: number,
	depth = 0,
): Promise<number[] | undefined> {
	if (depth > MAX_FUNCTION_DEPTH || document.work.tokensLeft < 0) return undefined;
	const dict = functionDict(await document.resolve(fnValue));
	const params = dict && (await paramsOf(document, dict));
	if (!params) return undefined;
	if (params.type === 2) {
		const start = params.c0.length ? params.c0 : [0];
		const end = params.c1.length ? params.c1 : [1];
		const k = Math.pow(Math.max(0, Math.min(1, t)), params.n);
		return start.map((v, i) => v + k * ((end[i] ?? v) - v));
	}
	const { bounds, encode, domain } = params;
	// The piece is found by scanning the bounds, so the scan is paid for.
	document.work.tokensLeft -= bounds.length + 1;
	const [d0, d1] = domain;
	const x = d0 + t * (d1 - d0);
	let index = 0;
	while (index < bounds.length && x > bounds[index]!) index++;
	const subStart = index === 0 ? d0 : bounds[index - 1]!;
	const subEnd = index < bounds.length ? bounds[index]! : d1;
	const span = subEnd - subStart;
	const local = span > 0 ? (x - subStart) / span : 0;
	const e0 = encode[index * 2] ?? 0;
	const e1 = encode[index * 2 + 1] ?? 1;
	return evalFunction(document, params.functions[index], e0 + local * (e1 - e0), depth + 1);
}

async function readStops(
	document: PdfDocument,
	dict: PdfDict,
	fnValue: PdfValue | undefined,
): Promise<{ pos: number; color: string }[]> {
	const params = await paramsOf(document, dict);
	const positions = new Set<number>([0, 1]);
	if (params?.type === 3) {
		const [d0, d1] = params.domain;
		const span = d1 - d0 || 1;
		for (const b of params.bounds) positions.add(Math.max(0, Math.min(1, (b - d0) / span)));
	}
	const sorted = [...positions].sort((a, b) => a - b);
	const stops: { pos: number; color: string }[] = [];
	for (const pos of sorted) {
		const values = await evalFunction(document, fnValue, pos);
		if (values?.length) stops.push({ pos, color: componentsToHex(values) });
	}
	return stops;
}

/** Reads a PDF Shading dictionary (Type 2 axial or Type 3 radial) into a gradient fill. */
export async function readPdfShading(
	document: PdfDocument,
	shadingValue: PdfValue | undefined,
	ctm: Matrix,
	page: Matrix,
): Promise<PdfGradientFill | undefined> {
	const dict = await document.dict(shadingValue);
	if (!dict) return undefined;
	const type = await document.resolve(dict.get('ShadingType'));
	if (type !== 2 && type !== 3) return undefined;
	// The stops are kept by the function, so shadings that share one function read it once.
	const fnValue = dict.get('Function');
	const fnDict = functionDict(await document.resolve(fnValue));
	if (!fnDict) return undefined;
	const stops = await document.memo('shading-stops', fnDict, () =>
		readStops(document, fnDict, fnValue),
	);
	if (stops.length < 2) return undefined;
	if (type === 3) return { kind: 'radial', stops };
	const coords = await numberArray(document, dict.get('Coords'), 6);
	let angle = 0;
	if (coords.length >= 4) {
		const m = multiply(ctm, page);
		const [x0, y0] = apply(m, coords[0]!, coords[1]!);
		const [x1, y1] = apply(m, coords[2]!, coords[3]!);
		const deg = (Math.atan2(y1 - y0, x1 - x0) * 180) / Math.PI;
		angle = ((deg % 360) + 360) % 360;
	}
	return { kind: 'linear', angle, stops };
}

/**
 * The first colour a tiling pattern's content sets, or undefined. The pattern is decoded once per
 * document, and what it inflates to is charged to the document's content byte budget, so a
 * pattern set many times, or many bombs, cannot cost more than the budget allows.
 */
async function tilingColor(document: PdfDocument, stream: PdfStream): Promise<string | undefined> {
	if (document.work.bytesLeft < 0) return undefined;
	try {
		const bytes = await document.streamBytes(stream);
		document.work.bytesLeft -= bytes.length;
		const lexer = new PdfLexer(bytes);
		const ops: PdfValue[] = [];
		for (let i = 0; i < 500; i++) {
			const tok = lexer.object();
			if (tok === EOF) break;
			if (!(tok instanceof PdfKeyword)) {
				ops.push(tok);
				continue;
			}
			if (['g', 'rg', 'k', 'G', 'RG', 'K'].includes(tok.word)) {
				const nums = ops.filter(isNumber);
				if (nums.length) return componentsToHex(nums);
			}
			ops.length = 0;
		}
	} catch (error) {
		// An over-limit stream was inflated up to the limit before it failed; that work is charged.
		if (error instanceof PdfLimitError) document.work.bytesLeft -= document.limits.maxStreamBytes;
		// Keep the fallback colour if the tiling stream cannot be inspected.
	}
	return undefined;
}

/** A fill with a mesh shading, which only a picture can hold (`content-mesh.ts`). */
export interface PdfMeshFill {
	shading: PdfStream;
	matrix: Matrix;
}

/**
 * Reads a PDF Pattern resource (Type 2 shading pattern or Type 1 tiling pattern). `ctm` is the matrix
 * the page or form that sets it starts with, not the current one (ISO 32000-1 section 8.7.3.1).
 */
export async function readPdfPattern(
	document: PdfDocument,
	resources: PdfDict,
	name: string,
	ctm: Matrix,
	page: Matrix,
	fallbackColor: string,
): Promise<
	| {
			gradient?: PdfGradientFill;
			patternFill?: PdfPatternFill;
			/** A mesh shading, and the way from its space to the page. */
			mesh?: PdfMeshFill;
	  }
	| undefined
> {
	const patterns = await document.dict(resources.get('Pattern'));
	const raw = await document.resolve(patterns?.get(name));
	const dict = raw instanceof PdfStream ? raw.dict : isDict(raw) ? raw : undefined;
	if (!dict) return undefined;
	const type = await document.resolve(dict.get('PatternType'));
	if (type === 2) {
		const matVals = await numberArray(document, dict.get('Matrix'), 6);
		const patMat: Matrix = matVals.length === 6 ? (matVals as Matrix) : [1, 0, 0, 1, 0, 0];
		const toUser = multiply(patMat, ctm);
		const shading = await document.resolve(dict.get('Shading'));
		// Only mesh shadings are streams.
		if (shading instanceof PdfStream) return { mesh: { shading, matrix: multiply(toUser, page) } };
		const gradient = await readPdfShading(document, shading, toUser, page);
		return gradient ? { gradient } : undefined;
	}
	if (type === 1) {
		let fg = fallbackColor;
		const paintType = await document.resolve(dict.get('PaintType'));
		if (paintType === 1 && raw instanceof PdfStream)
			fg = (await document.memo('tiling-color', raw, () => tilingColor(document, raw))) ?? fg;
		const nameLower = name.toLowerCase();
		const preset = nameLower.includes('diag')
			? 'ltDnDiag'
			: nameLower.includes('horz')
				? 'ltHorz'
				: nameLower.includes('vert')
					? 'ltVert'
					: nameLower.includes('cross')
						? 'smGrid'
						: 'pct25';
		const isColor = isName(await document.resolve(dict.get('Type'))) || paintType !== undefined;
		return isColor ? { patternFill: { preset, fg, bg: '#ffffff' } } : undefined;
	}
	return undefined;
}
