import type { PdfSceneMatrix as Matrix } from 'ooxml-core/pdf/write';

export { IDENTITY } from 'ooxml-core/pdf/write';
export type {
	ImageItem,
	PathItem,
	PathStroke,
	PdfClip,
	PdfSceneItem as DisplayItem,
	PdfSceneMatrix as Matrix,
	Rgba,
	SvgItem,
	TextItem,
} from 'ooxml-core/pdf/write';

export function multiply(outer: Matrix, inner: Matrix): Matrix {
	const [a, b, c, d, e, f] = outer;
	const [A, B, C, D, E, F] = inner;
	return [
		a * A + c * B,
		b * A + d * B,
		a * C + c * D,
		b * C + d * D,
		a * E + c * F + e,
		b * E + d * F + f,
	];
}
