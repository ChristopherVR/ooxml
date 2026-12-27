/** The size of a new object, scaled down in proportion where it is larger than its place. */
export function fittedObjectSize(
	{ widthPx, heightPx }: { widthPx: number; heightPx: number },
	maxWidth: number,
	maxHeight: number,
): { width: number; height: number } {
	const scale = Math.min(1, maxWidth / widthPx, maxHeight / heightPx);
	return {
		width: Math.max(1, Math.round(widthPx * scale)),
		height: Math.max(1, Math.round(heightPx * scale)),
	};
}
