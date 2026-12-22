// `PidLidAppointmentRecur` ([MS-OXOCAL] 2.2.1.44.1, the RecurrencePattern structure) as an iCalendar
// recurrence rule, so an Outlook item's repetition is described by the same code as an invitation's.
// Only the Gregorian patterns Outlook's dialog writes are converted; nothing is expanded into dates.

const DAYS = ['SU', 'MO', 'TU', 'WE', 'TH', 'FR', 'SA'];
const MINUTES_PER_DAY = 1440;
const EPOCH_MS = Date.UTC(1601, 0, 1);

export interface MsgRecurrence {
	rule: string;
	/** Dates that were moved, changed or cancelled. */
	exceptions: number;
}

/** The rule, or `undefined` when the bytes are damaged or the pattern is not one converted here. */
export function msgRecurrence(bytes: Uint8Array): MsgRecurrence | undefined {
	try {
		return readPattern(new DataView(bytes.buffer, bytes.byteOffset, bytes.byteLength));
	} catch {
		return undefined; // Truncated.
	}
}

function readPattern(view: DataView): MsgRecurrence | undefined {
	const word = (at: number) => view.getUint16(at, true);
	const pattern = word(6);
	const calendar = word(8);
	// The default, Gregorian and US Gregorian calendars; the others count other months.
	if (word(0) !== 0x3004 || calendar > 2 || pattern > 4) return undefined;
	let at = 14;
	const next = () => {
		at += 4;
		return view.getUint32(at - 4, true);
	};
	const period = next();
	at += 4; // SlidingFlag
	const detail = pattern ? next() : 0;
	const nth = pattern === 3 ? next() : 0;
	const endType = next();
	const count = next();
	const firstDay = next();
	const exceptions = next();
	at += exceptions * 4;
	const modified = next();
	at += modified * 4;
	const start = new Date(EPOCH_MS + next() * 60_000);
	const end = new Date(EPOCH_MS + next() * 60_000);

	const parts: string[] = [];
	let valid = false;
	const repeat = (unit: string, every: number) => {
		valid = Number.isInteger(every) && every > 0 && every < 1000;
		parts.push(`FREQ=${unit}`);
		if (every !== 1) parts.push(`INTERVAL=${every}`);
	};
	const days = DAYS.filter((_, day) => detail & (1 << day)).join();
	if (!pattern) repeat('DAILY', period / MINUTES_PER_DAY);
	else if (pattern === 1) {
		if (!days) return undefined;
		repeat('WEEKLY', period);
		parts.push(`BYDAY=${days}`);
		if (period > 1 && DAYS[firstDay]) parts.push(`WKST=${DAYS[firstDay]}`);
	} else {
		if (word(4) === 0x200d) {
			repeat('YEARLY', period / 12);
			parts.push(`BYMONTH=${start.getUTCMonth() + 1}`);
		} else repeat('MONTHLY', period);
		if (pattern === 3) {
			if (!days || nth < 1 || nth > 5) return undefined;
			const place = nth === 5 ? -1 : nth;
			parts.push(days.length === 2 ? `BYDAY=${place}${days}` : `BYDAY=${days};BYSETPOS=${place}`);
		} else {
			if (detail < 1 || detail > 31) return undefined;
			// Day 31 is the last day of any month ([MS-OXCICAL], Monthly Recurrences).
			parts.push(`BYMONTHDAY=${pattern === 4 || detail === 31 ? -1 : detail}`);
		}
	}
	if (!valid) return undefined;
	if (endType === 0x2021) parts.push(`UNTIL=${end.toISOString().slice(0, 10).replace(/-/g, '')}`);
	else if (endType === 0x2022) parts.push(`COUNT=${count}`);
	else if (endType !== 0x2023 && endType !== 0xffffffff) return undefined;
	return { rule: parts.join(';'), exceptions };
}
