import { fieldName } from '../field-runs';
import { isWordNavigableHref, parseSimpleHyperlinkField } from '../hyperlink';
import type { TextRun } from '../model';
import type { ImportedDocument } from './import-document';
import { rtfLabel, subgroups } from './rtf-format';
import type { RtfState } from './rtf-story';
import { destination, type RtfGroup } from './rtf-syntax';

// Only local codes are promoted to live Word fields. Other fields contribute
// their saved result. Hyperlinks go through the same policy as DOCX links.
const LOCAL = new Set([
	'PAGE',
	'NUMPAGES',
	'SECTION',
	'SECTIONPAGES',
	'DATE',
	'TIME',
	'CREATEDATE',
	'SAVEDATE',
	'PRINTDATE',
	'TITLE',
	'AUTHOR',
	'SUBJECT',
	'KEYWORDS',
	'COMMENTS',
	'LASTSAVEDBY',
	'REVNUM',
	'NUMCHARS',
	'NUMWORDS',
	'DOCPROPERTY',
	'DOCVARIABLE',
	'REF',
	'NOTEREF',
	'PAGEREF',
	'SEQ',
	'STYLEREF',
	'LISTNUM',
	'AUTONUM',
	'IF',
	'COMPARE',
	'MERGEFIELD',
	'MERGEREC',
	'MERGESEQ',
	'QUOTE',
	'SYMBOL',
	'EQ',
	'TOC',
	'TC',
	'INDEX',
	'XE',
	'CITATION',
	'BIBLIOGRAPHY',
]);

interface Field {
	result?: RtfGroup;
	code: TextRun[];
	end?: TextRun;
}

/** Preserve nested field boundaries in an instruction. A cached value inside
 * an instruction is code, never part of the document's visible text. */
export function rtfField(
	group: RtfGroup,
	state: RtfState,
	document: ImportedDocument,
	decode: (raw: string) => string,
	plain: boolean,
	depth = 0,
): Field {
	const parts = subgroups(group);
	const instruction = parts.find((part) => destination(part) === 'fldinst');
	const result = parts.find((part) => destination(part) === 'fldrslt');
	const output: Field = { code: [], ...(result && { result }) };
	if (!instruction || depth > 32) return output;
	const id = document.id();
	const code: TextRun[] = [];
	let valid = true;
	let nested = false;
	const literals: string[] = [];
	const push = (text: string) => {
		if (!text) return;
		literals.push(text);
		code.push({ text: '', fieldCode: text, fieldInstanceId: id });
	};
	const tail = rtfLabel(instruction, decode, state.uc, (field, prefix, uc) => {
		push(prefix);
		nested = true;
		if (!valid || plain) return;
		const part = rtfField(field, { ...state, uc }, document, decode, false, depth + 1);
		if (!part.end) {
			valid = false;
			return;
		}
		for (const run of part.code) code.push(run);
		if (part.result) {
			const value = rtfLabel(part.result, decode, uc);
			if (value)
				code.push({ text: '', fieldCode: value, fieldInstanceId: part.end.fieldInstanceId! });
		}
		code.push(part.end);
	});
	push(tail);
	const instr = literals.join('').trim();
	if (!nested && !depth) {
		const link = parseSimpleHyperlinkField(instr);
		if (link && (link.anchor || isWordNavigableHref(link.href))) {
			state.link = link;
			return output;
		}
	}
	if (plain) return output;
	const first = code[0]?.fieldCode?.trim() ?? '';
	if (!valid || (!LOCAL.has(fieldName(first)) && !first.startsWith('='))) {
		if (!depth)
			document.model.warnings.push('An unsupported RTF field was imported as its saved result.');
		return output;
	}
	const flags: NonNullable<TextRun['fieldFlags']> = {};
	for (const item of group.items) {
		if (item.kind !== 'control') continue;
		if (item.word === 'fldlock') flags.locked = item.value !== 0;
		if (item.word === 'flddirty') flags.dirty = item.value !== 0;
	}
	const begin: TextRun = { text: '', fieldChar: 'begin', fieldInstanceId: id };
	if (Object.keys(flags).length) begin.fieldFlags = flags;
	code.unshift(begin);
	code.push({ text: '', fieldChar: 'separate', fieldInstanceId: id });
	state.field = { instr };
	state.fieldInstanceId = id;
	output.code = code;
	output.end = { text: '', fieldChar: 'end', fieldInstanceId: id };
	return output;
}
