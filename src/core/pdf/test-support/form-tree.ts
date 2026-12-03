import { buildPdf, stream } from './build';

/**
 * A one-page PDF whose page draws form 0, and whose form k draws form k+1 `fan` times, down to
 * `depth` forms: the last one paints one rectangle. The page runs `fan ** (depth - 1)` rectangles.
 */
export function formTreePdf(fan: number, depth: number): Uint8Array {
	const forms: Uint8Array[] = [];
	for (let k = 0; k < depth; k++) {
		const last = k + 1 === depth;
		const content = last ? '0 0 10 10 re f ' : `/F${k + 1} Do `.repeat(fan);
		const resources = last ? '' : `/Resources << /XObject << /F${k + 1} ${6 + k + 1} 0 R >> >>`;
		forms.push(stream(`/Type /XObject /Subtype /Form /BBox [0 0 100 100] ${resources}`, content));
	}
	return buildPdf([
		'<< /Type /Catalog /Pages 2 0 R >>',
		'<< /Type /Pages /Kids [3 0 R] /Count 1 >>',
		'<< /Type /Page /Parent 2 0 R /MediaBox [0 0 612 792] /Contents 4 0 R /Resources << /XObject << /F0 6 0 R >> >> >>',
		stream('', '/F0 Do'),
		'<< >>',
		...forms,
	]);
}
