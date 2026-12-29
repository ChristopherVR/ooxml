import { visioIsoDateSerial } from './date-cache';
import { formatVisioFieldValue } from './text-fields';

const LONG_DATE = '{{dddd, MMMM d, yyyy}}';
/** Validate using the existing English token formatter, including the actual weekday.
 * Do not infer this profile from the current locale or from month names alone. */
function englishLongDateProfile(cached: string): boolean {
	const match = /^[A-Za-z]+, [A-Za-z]+ (\d+), (\d{4})$/.exec(cached);
	if (!match) return false;
	for (let month = 0; month < 12; month++) {
		const candidate = new Date(0);
		candidate.setUTCFullYear(Number(match[2]), month, Number(match[1]));
		if (
			candidate.getTime() >= Date.UTC(1899, 11, 30) &&
			formatVisioFieldValue({ kind: 'date', date: candidate }, LONG_DATE) === cached
		)
			return true;
	}
	return false;
}

/** Native system pictures are locale-dependent. Admit only a validated stored ISO
 * or English long-date profile, with measured English time suffixes for 211/212. */
export function systemDatePicture(date: Date, code: string, cached: string): string | undefined {
	if (
		!Number.isFinite(date.getTime()) ||
		date.getTime() < Date.UTC(1899, 11, 30) ||
		date.getUTCFullYear() > 9999
	)
		return undefined;
	if (code === '204') return formatVisioFieldValue({ kind: 'date', date }, '{{yyyy-MM-dd}}');
	if (code === '21' || code === '201')
		return englishLongDateProfile(cached)
			? formatVisioFieldValue({ kind: 'date', date }, LONG_DATE)
			: undefined;
	if (code === '20' || code === '200') {
		if (!/^\d{4}-\d{2}-\d{2}$/.test(cached) || visioIsoDateSerial(cached) === undefined)
			return undefined;
		return formatVisioFieldValue({ kind: 'date', date }, '{{yyyy-MM-dd}}');
	}
	if (code !== '211' && code !== '212') return undefined;
	const match = /^(\d{4}-\d{2}-\d{2}) (?:[1-9]|1[0-2]):[0-5]\d(:[0-5]\d)? [AP]M$/.exec(cached);
	if (!match || (code === '212') !== (match[2] !== undefined)) return undefined;
	if (visioIsoDateSerial(match[1]!) === undefined) return undefined;
	return formatVisioFieldValue(
		{ kind: 'date', date },
		code === '211' ? '{{yyyy-MM-dd h:mm tt}}' : '{{yyyy-MM-dd h:mm:ss tt}}',
	);
}
