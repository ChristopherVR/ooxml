type Matrix = [number, number, number, number, number, number];
const multiply = (m: Matrix, n: Matrix): Matrix => [
	m[0] * n[0] + m[2] * n[1],
	m[1] * n[0] + m[3] * n[1],
	m[0] * n[2] + m[2] * n[3],
	m[1] * n[2] + m[3] * n[3],
	m[0] * n[4] + m[2] * n[5] + m[4],
	m[1] * n[4] + m[3] * n[5] + m[5],
];
/** All transforms from the page to `element`, as one matrix. */
export function toPage(element: Element | null): Matrix {
	if (!element) return [1, 0, 0, 1, 0, 0];
	let result = toPage(element.parentElement);
	for (const [, kind, list] of (element.getAttribute('transform') ?? '').matchAll(
		/(\w+)\(([^)]*)\)/g,
	)) {
		const v = list!
			.trim()
			.split(/[\s,]+/)
			.map(Number);
		const turn = (v[0]! * Math.PI) / 180;
		result = multiply(
			result,
			kind === 'matrix'
				? (v as Matrix)
				: kind === 'translate'
					? [1, 0, 0, 1, v[0]!, v[1]!]
					: kind === 'rotate'
						? [Math.cos(turn), Math.sin(turn), -Math.sin(turn), Math.cos(turn), 0, 0]
						: [v[0]!, 0, 0, v[1]!, 0, 0],
		);
	}
	return result;
}

/** Where a row of text starts on the page, in inches, and which way it runs, in degrees. */
export function rowPlace(row: Element): { x: number; y: number; angle: number; mirrored: boolean } {
	const [a, b, c, d, e, f] = toPage(row);
	const left = Number(row.getAttribute('x')),
		base = Number(row.getAttribute('y'));
	return {
		x: a * left + c * base + e,
		y: b * left + d * base + f,
		angle: (Math.atan2(-b, a) * 180) / Math.PI,
		mirrored: a * d - b * c < 0,
	};
}
