// `PidLidAppointmentRecur` ([MS-OXOCAL] 2.2.1.44.1, the RecurrencePattern structure) as an iCalendar
// recurrence rule, so an Outlook item's repetition is described by the same code as an invitation's.
// Only the Gregorian patterns Outlook's dialog writes are converted; nothing is expanded into dates.

import { MAX_DATES, type EmailSeriesDate } from './calendar-dates';

const DAYS = ['SU', 'MO', 'TU', 'WE', 'TH', 'FR', 'SA'];
const MINUTES_PER_DAY = 1440;
const EPOCH_MS = Date.UTC(1601, 0, 1);

export interface MsgRecurrence {
	rule: string;
	/** Dates that were moved, changed or cancelled. */
	exceptions: number;
	/** Those that could be read, up to a limit, at the wall-clock time of the series. */
	dates?: EmailSeriesDate[];
}

/** The rule, or `undefined` when the bytes are damaged or the pattern is not one converted here. */
export function msgRecurrence(
	bytes: Uint8Array,
	series: MsgSeries = {},
): MsgRecurrence | undefined {
	try {
		return readPattern(new DataView(bytes.buffer, bytes.byteOffset, bytes.byteLength), series);
	} catch {
		return undefined; // Truncated.
	}
}

function readPattern(view: DataView, series: MsgSeries): MsgRecurrence | undefined {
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
	const removed = at;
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
	const dates = readDates(view, removed, exceptions, modified, at, series);
	return { rule: parts.join(';'), exceptions, ...(dates.length && { dates }) };
}

/** What the item says of its series besides the pattern. */
export interface MsgSeries {
	/** The time zone of the series, in words: its dates are stored in the clock of that zone. */
	zone?: string;
	allDay?: boolean;
}

const wallClock = (minutes: number, { zone, allDay }: MsgSeries) => ({
	date: new Date(EPOCH_MS + minutes * 60_000),
	floating: true,
	...(allDay ? { allDay } : zone && { zone }),
});

/**
 * The single dates of a series: the days listed at `removed`, of which those with an ExceptionInfo
 * ([MS-OXOCAL] 2.2.1.44.2, after the pattern at `at`) were changed and the others cancelled. What a
 * damaged item leaves in doubt is left out, so that it is counted and not shown as cancelled.
 */
function readDates(
	view: DataView,
	removed: number,
	count: number,
	modified: number,
	at: number,
	series: MsgSeries,
): EmailSeriesDate[] {
	const dates: EmailSeriesDate[] = [];
	const changed = new Set<number>();
	const long = (offset: number) => view.getUint32(offset, true);
	try {
		// ReaderVersion2, WriterVersion2 and the series' start and end offsets come first.
		if (modified) {
			if (view.getUint16(at + 16, true) !== modified) return [];
			let info = at + 18;
			for (let index = 0; index < modified; index++) {
				const [start, end, original] = [long(info), long(info + 4), long(info + 8)];
				const flags = view.getUint16(info + 12, true);
				info += 14;
				const texts: string[] = [];
				const unread: ('summary' | 'location')[] = [];
				let allDay = series.allDay ?? false;
				// The fields a changed date overrides, in the order of their flags.
				for (let bit = 0; bit < 9; bit++) {
					const has = flags & (1 << bit);
					if (bit !== 0 && bit !== 4) {
						// One date may last the whole day, or not, unlike the others (SubType).
						if (has && bit === 7) allDay = long(info) !== 0;
						if (has) info += 4;
						continue;
					}
					const size = has ? view.getUint16(info + 2, true) : 0;
					if (has) info += 4 + size;
					if (info > view.byteLength) return [];
					// The text in the item's own code page: only plain ASCII is sure.
					const text = String.fromCharCode(
						...new Uint8Array(view.buffer, view.byteOffset + info - size, Math.min(size, 200)),
					);
					const plain = /^[\x20-\x7e]*$/.test(text) ? text.trim() : '';
					texts.push(plain);
					if (has && !plain) unread.push(bit ? 'location' : 'summary');
				}
				changed.add(Math.floor(original / MINUTES_PER_DAY));
				if (dates.length >= MAX_DATES) continue;
				const [summary, location] = texts;
				dates.push({
					kind: 'changed',
					date: wallClock(original, series),
					start: wallClock(start, { ...series, allDay }),
					end: wallClock(end, { ...series, allDay }),
					...(summary && { summary }),
					...(location && { location }),
					...(unread.length && { unread }),
				});
			}
		}
		for (let index = 0; index < count && dates.length < MAX_DATES; index++) {
			const day = long(removed + index * 4);
			if (!changed.has(Math.floor(day / MINUTES_PER_DAY)))
				dates.push({ kind: 'cancelled', date: wallClock(day, { allDay: true }) });
		}
		return dates;
	} catch {
		return []; // Truncated.
	}
}
