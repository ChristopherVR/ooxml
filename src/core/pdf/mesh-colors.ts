/** The colours a shading function gives a mesh, read once at even steps. */
import type { PdfDocument } from './document';
import type { PdfValue } from './objects';
import { evalFunction, functionDict, MAX_COMPONENTS, paramsOf } from './shading';

/** Places a function is read at for the colours of a mesh. */
const FUNCTION_STEPS = 256;

/**
 * What a shading function (or an array of them, one for each component) gives at even steps from
 * `from` to `to`; undefined for a function that cannot be read.
 */
export async function functionColors(
	document: PdfDocument,
	value: PdfValue | undefined,
	from: number,
	to: number,
): Promise<number[][] | undefined> {
	const resolved = await document.resolve(value);
	const parts = Array.isArray(resolved) ? resolved : [value];
	if (!parts.length || parts.length > MAX_COMPONENTS) return undefined;
	const domains: { piecewise: boolean; low: number; high: number }[] = [];
	for (const part of parts) {
		const dict = functionDict(await document.resolve(part));
		const params = dict && (await paramsOf(document, dict));
		if (!params) return undefined;
		const [low, high] = params.domain;
		domains.push({ piecewise: params.type === 3, low, high });
	}
	document.work.tokensLeft -= FUNCTION_STEPS * parts.length;
	const out: number[][] = [];
	for (let step = 0; step < FUNCTION_STEPS; step++) {
		const at = from + ((to - from) * step) / (FUNCTION_STEPS - 1);
		const values: number[] = [];
		for (const [index, part] of parts.entries()) {
			const { piecewise, low, high } = domains[index]!;
			const x = Math.max(low, Math.min(high, at));
			// A stitched function is evaluated by where it is in its domain, others by the value itself.
			const result = await evalFunction(
				document,
				part,
				piecewise ? (x - low) / (high - low || 1) : x,
			);
			if (!result?.length) return undefined;
			values.push(...result);
		}
		out.push(values);
	}
	return out;
}
