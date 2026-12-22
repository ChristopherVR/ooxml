// The date an all-day Outlook item falls on: its start is stored in UTC, so the midnight it means is
// found with the item's own time zone, a persisted TZDEFINITION ([MS-OXOCAL] 2.2.1.41).

const DAY_MS = 86_400_000;

/** When a zone changes to standard or daylight time in `year` (a SYSTEMTIME), as local time. */
function switchDate(view: DataView, at: number, year: number): number | undefined {
	const field = (index: number) => view.getUint16(at + index * 2, true);
	const month = field(1);
	if (!month) return undefined;
	const time = field(4) * 3_600_000 + field(5) * 60_000;
	if (field(0)) return Date.UTC(field(0), month - 1, field(3)) + time;
	// The `day`th `weekday` of the month; the fifth is the last.
	const first = new Date(Date.UTC(year, month - 1, 1)).getUTCDay();
	let day = 1 + ((field(2) - first + 7) % 7) + 7 * (field(3) - 1);
	while (day > new Date(Date.UTC(year, month, 0)).getUTCDate()) day -= 7;
	return Date.UTC(year, month - 1, day) + time;
}

/** `date` as wall-clock time in the zone of `definition`, or `undefined` when that is damaged. */
function wallTime(date: Date, definition: Uint8Array): number | undefined {
	const view = new DataView(definition.buffer, definition.byteOffset, definition.byteLength);
	const word = (at: number) => view.getUint16(at, true);
	if (view.getUint8(0) !== 2) return undefined;
	const rules = 4 + word(2);
	const count = Math.min(word(rules - 2), 1024);
	let rule: number | undefined;
	for (let index = 0, at = rules; index < count; index++, at += 4 + word(at + 2))
		// The rule in effect (TZRULE_FLAG_EFFECTIVE_TZREG), else the first.
		if (rule === undefined || word(at + 4) & 2) rule = at;
	if (rule === undefined) return undefined;
	const minutes = (at: number) => view.getInt32(at, true) * 60_000;
	const utc = date.getTime();
	const bias = minutes(rule + 22);
	const standard = bias + minutes(rule + 26);
	const daylight = bias + minutes(rule + 30);
	const year = new Date(utc - bias).getUTCFullYear();
	const toStandard = switchDate(view, rule + 34, year);
	const toDaylight = switchDate(view, rule + 50, year);
	if (toStandard === undefined || toDaylight === undefined) return utc - standard;
	// Each switch is given in the time in effect before it.
	const from = toDaylight + standard;
	const to = toStandard + daylight;
	const summer = from < to ? utc >= from && utc < to : utc >= from || utc < to;
	return utc - (summer ? daylight : standard);
}

/** The day that starts at `date` in the zone of `definition`, or `undefined` when none does. */
export function msgAllDay(date: Date, definition: Uint8Array | undefined): Date | undefined {
	try {
		const wall = definition && wallTime(date, definition);
		return wall !== undefined && wall % DAY_MS === 0 ? new Date(wall) : undefined;
	} catch {
		return undefined; // Truncated.
	}
}
