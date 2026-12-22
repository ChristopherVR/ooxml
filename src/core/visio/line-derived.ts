// The cells of a drawn line or connector that Visio computes from its two ends. Their caches can go
// stale when the ends come from different people of a shared drawing.
export interface LineEnds {
	bx: number;
	by: number;
	ex: number;
	ey: number;
}
/** The size comes first: the local pin is half of it. */
export const LINE_DERIVED = [
	'PinX',
	'PinY',
	'Width',
	'Height',
	'Angle',
	'LocPinX',
	'LocPinY',
] as const;

/** What the formula `source` of a line's cell gives; undefined when it is not one of a line's own. */
export function derivedLineValue(
	source: string | undefined,
	{ bx, by, ex, ey }: LineEnds,
	/** The value of another cell of the line. */
	at: (name: 'Width' | 'Height') => number,
): number | undefined {
	switch (source?.replace(/\s+/g, '').toLowerCase()) {
		case '(beginx+endx)/2':
			return (bx + ex) / 2;
		case '(beginy+endy)/2':
			return (by + ey) / 2;
		case 'endx-beginx':
			return ex - bx;
		case 'endy-beginy':
			return ey - by;
		case 'sqrt((endx-beginx)^2+(endy-beginy)^2)':
			return Math.hypot(ex - bx, ey - by);
		case 'atan2(endy-beginy,endx-beginx)':
			return Math.atan2(ey - by, ex - bx);
		case 'width*0.5':
			return at('Width') / 2;
		case 'height*0.5':
			return at('Height') / 2;
	}
	return undefined;
}

/** A plain right-angle route to (`dx`, `dy`) from the begin point: its bends and the end. */
export const plainRoute = (dx: number, dy: number): [x: number, y: number][] => [
	[dx / 2, 0],
	[dx / 2, dy],
	[dx, dy],
];
