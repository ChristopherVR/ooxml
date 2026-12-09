/** The kiosk restart interval is an optional PresentationML unsignedInt, in milliseconds. */
export function parseKioskRestartTime(value: unknown): number | undefined {
	let milliseconds: number;
	if (typeof value === 'number') {
		milliseconds = value;
	} else if (typeof value === 'string' && /^[+-]?\d+$/u.test(value.trim())) {
		milliseconds = Number(value);
	} else {
		return undefined;
	}
	return Number.isInteger(milliseconds) && milliseconds >= 0 && milliseconds <= 0xffff_ffff
		? Math.abs(milliseconds)
		: undefined;
}
