import { documentParagraphs } from './cell-blocks';
import { applyFieldFormat, parseFieldInstruction, type ParsedField } from './field-format';
import { fieldTokens } from './field-instruction';
import { fieldResultSpans } from './field-result-spans';
import { fieldName } from './field-runs';
import type { Block, Paragraph } from './model';

function sequenceValue(
	field: ParsedField,
	previous: number | null | undefined,
): number | null | undefined {
	const restart = field.switches.get('r');
	if (restart !== undefined)
		return typeof restart === 'string' && /^-?\d+$/u.test(restart) ? Number(restart) : null;
	if (field.switches.has('c') || previous === null) return previous;
	return (previous ?? 0) + 1;
}

/** Calculated sequence values in one story, keyed by the field's source position. */
export function sequenceFieldResults(
	blocks: readonly Block[],
): WeakMap<Paragraph, Map<number, string>> {
	const results = new WeakMap<Paragraph, Map<number, string>>();
	const counts = new Map<string, number | null>();
	for (const paragraph of documentParagraphs(blocks)) {
		if (!paragraph.runs.some((run) => run.field || run.fieldChar)) continue;
		for (const span of fieldResultSpans(paragraph.runs, { resultless: true })) {
			if (fieldName(span.instr) !== 'SEQ') continue;
			const name = fieldTokens(span.instr)[1];
			if (name?.kind !== 'text' || !name.value) continue;
			const id = name.value.toLowerCase();
			const field = parseFieldInstruction(span.instr, {
				c: 'flag',
				n: 'flag',
				r: 'arg',
				h: 'flag',
			});
			if (!field) {
				// An unsupported advance (such as a chapter reset) makes subsequent numbers unknown.
				counts.set(id, null);
				continue;
			}
			if (field.args.length !== 1) continue; // A bookmarked reference does not advance the count.
			const value = sequenceValue(field, counts.get(id));
			if (value === undefined) continue;
			if (value === null || !Number.isSafeInteger(value)) {
				counts.set(id, null);
				continue;
			}
			counts.set(id, value);
			const entries = results.get(paragraph) ?? new Map<number, string>();
			entries.set(
				span.from,
				field.switches.has('h') && !field.format.steps.length
					? ''
					: applyFieldFormat(String(value), field.format),
			);
			results.set(paragraph, entries);
		}
	}
	return results;
}
