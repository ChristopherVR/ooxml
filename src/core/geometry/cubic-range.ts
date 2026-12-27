/** The least and greatest value one coordinate of a cubic Bezier takes: where it reaches, not its control points. */
export function cubicRange(
	p0: number,
	p1: number,
	p2: number,
	p3: number,
): [least: number, greatest: number] {
	const values = [p0, p3];
	// It turns where a third of its derivative, a t^2 + b t + c, is zero.
	const a = p3 - p0 + 3 * (p1 - p2),
		b = 2 * (p0 - 2 * p1 + p2),
		c = p1 - p0;
	// Neither root is lost when a or c is zero; one that does not exist is no number in between.
	const q = (b + (b < 0 ? -1 : 1) * Math.sqrt(b * b - 4 * a * c)) / -2;
	for (const t of [q / a, c / q])
		if (t > 0 && t < 1) {
			const u = 1 - t;
			values.push(u * u * u * p0 + 3 * u * t * (u * p1 + t * p2) + t * t * t * p3);
		}
	return [Math.min(...values), Math.max(...values)];
}
