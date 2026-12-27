import type { VisioDiagnostic } from './model';
import type { Report } from './sheet';

const MAX_CHARACTERS = 1_000_000;
const marker: VisioDiagnostic = {
	code: 'diagnostics-truncated',
	severity: 'warning',
	message: 'Additional diagnostic content was omitted by the configured count or character limits.',
};
/** Bound retained strings before constructing deduplication keys. */
export function diagnosticCollector(maxCount: number): {
	report: Report;
	/** Keeps the place after what is reported so far, for something that is only known later. */
	later: () => Report;
	/** The diagnostics, with `first` (when given) ahead of the others and within the count. */
	finish: (first?: VisioDiagnostic) => VisioDiagnostic[];
} {
	const diagnostics: VisioDiagnostic[] = [],
		keys = new Set<string>();
	let characters = 0,
		truncated = false;
	const bounded = (value: string, max: number) => {
		if (value.length <= max) return value;
		truncated = true;
		return value.slice(0, max - 1) + '…';
	};
	/** Places kept for later, in the order of the list. */
	const places: { at: number }[] = [];
	const add = (place: { at: number } | undefined, ...given: Parameters<Report>) => {
		const [code, message, context = {}] = given;
		if (diagnostics.length >= maxCount) {
			truncated = true;
			return;
		}
		const item: VisioDiagnostic = {
			code: bounded(code, 64),
			severity: context.severity ?? 'warning',
			message: bounded(message, 2048),
			...(context.part === undefined ? {} : { part: bounded(context.part, 1024) }),
			...(context.pageId === undefined ? {} : { pageId: bounded(context.pageId, 256) }),
			...(context.shapeId === undefined ? {} : { shapeId: bounded(context.shapeId, 1024) }),
		};
		const key = JSON.stringify(item);
		if (keys.has(key)) return;
		const size = Object.values(item).reduce((sum, value) => sum + value.length, 0);
		if (characters + size > MAX_CHARACTERS - 256) {
			truncated = true;
			return;
		}
		characters += size;
		keys.add(key);
		if (!place) return void diagnostics.push(item);
		diagnostics.splice(place.at, 0, item);
		for (let index = places.indexOf(place); index < places.length; index++) places[index]!.at++;
	};
	const report: Report = (...given) => add(undefined, ...given);
	return {
		report,
		later: () => {
			const place = { at: diagnostics.length };
			places.push(place);
			return (...given) => add(place, ...given);
		},
		finish: (first) => {
			if (first) {
				if (diagnostics.length >= maxCount) {
					diagnostics.pop();
					truncated = true;
				}
				diagnostics.unshift(first);
			}
			if (truncated) {
				if (diagnostics.length >= maxCount) diagnostics.pop();
				diagnostics.push({ ...marker });
			}
			return diagnostics;
		},
	};
}
