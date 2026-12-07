/** In fallback border layout, text clears both the inner half-stroke and up to a quarter point. */
export function wordCellInset(margin: number, border: number): number {
	return Math.max(margin, border / 2) + Math.min(border / 2, 0.32);
}
