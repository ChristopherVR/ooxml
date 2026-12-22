// Kept free of the pivot engine: the collaboration entry loads this module.
import { serialToYmd, ymdToSerial } from '../formula/date-serial';

const pad = (value: number, width = 2) => String(value).padStart(width, '0');

/** `2025-02-01T00:00:00` (the form pivot caches and timelines store) from a date serial. */
export function serialToIso(serial: number, date1904: boolean): string {
	const rounded = Math.round((serial - Math.floor(serial)) * 86_400);
	const { year, month, day } = serialToYmd(
		Math.floor(serial) + Number(rounded === 86_400),
		date1904,
	);
	const seconds = rounded % 86_400;
	const [h, m, s] = [Math.floor(seconds / 3600), Math.floor((seconds % 3600) / 60), seconds % 60];
	return `${pad(year, 4)}-${pad(month)}-${pad(day)}T${pad(h)}:${pad(m)}:${pad(s)}`;
}

/** The serial of an ISO date or date-time, or undefined when it is not one. */
export function isoToSerial(iso: string, date1904: boolean): number | undefined {
	const match = /^(\d{4})-(\d{2})-(\d{2})(?:T(\d{2}):(\d{2}):(\d{2})(?:\.\d+)?Z?)?$/.exec(
		iso.trim(),
	);
	if (!match) return undefined;
	const [year, month, day, h, m, s] = match.slice(1).map((part) => Number(part ?? 0));
	if (month! < 1 || month! > 12 || day! < 1 || day! > 31 || h! > 23 || m! > 59 || s! > 59)
		return undefined;
	const base = ymdToSerial(year!, month!, day!, date1904);
	return base === undefined
		? undefined
		: base + ((h ?? 0) * 3600 + (m ?? 0) * 60 + (s ?? 0)) / 86_400;
}
