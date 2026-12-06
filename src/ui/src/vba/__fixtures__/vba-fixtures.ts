/**
 * Test and demo data for the VBA elements: a small project, its macros, a generated module of
 * any length, and a simple highlighter standing in for the host's language service (the real one
 * lives in the VBA language package; this one only has to produce plausible tokens quickly).
 */
import type {
	VbaDiagnosticEntry,
	VbaEditorProject,
	VbaHighlighter,
	VbaMacrosModel,
	VbaProcedureEntry,
	VbaToken,
} from '../types';

const KEYWORDS = new Set(
	(
		'and as byref byval call case const debug dim do each else elseif end enum exit explicit false ' +
		'for function get goto if in is let like loop me mod new next not nothing null on option or ' +
		'preserve print private property public redim resume select set static step sub then to true ' +
		'type until wend while with xor'
	).split(' '),
);
const TYPES = new Set(
	'boolean byte currency date double integer long longlong object single string variant'.split(' '),
);

/** A quick line-based VBA tokenizer: enough for the demo and the tests, not a language service. */
export const demoHighlighter: VbaHighlighter = (source) => {
	const tokens: VbaToken[] = [];
	let base = 0;
	for (const line of source.split('\n')) {
		lexLine(line, base, tokens);
		base += line.length + 1;
	}
	return tokens;
};

function lexLine(line: string, base: number, out: VbaToken[]): void {
	const push = (kind: VbaToken['kind'], start: number, end: number): void => {
		out.push({ kind, start: base + start, end: base + end });
	};
	if (/^Attribute\s/i.test(line)) return push('header', 0, line.length);
	const directive = /^\s*#(If|ElseIf|Else|End If|Const)\b/i.exec(line);
	if (directive) return push('directive', line.indexOf('#'), line.length);
	let at = 0;
	while (at < line.length) {
		const char = line[at]!;
		if (char === ' ' || char === '\t') {
			at++;
		} else if (char === "'" || /^Rem(\s|$)/i.test(line.slice(at))) {
			return push('comment', at, line.length);
		} else if (char === '"') {
			let end = at + 1;
			while (end < line.length && !(line[end] === '"' && line[end + 1] !== '"')) end += line[end] === '"' ? 2 : 1;
			push('string', at, Math.min(line.length, end + 1));
			at = end + 1;
		} else if (char === '#' && /^#[^#\n]+#/.test(line.slice(at))) {
			const end = line.indexOf('#', at + 1) + 1;
			push('date', at, end);
			at = end;
		} else if (/[0-9&]/.test(char) && /^(&[HhOo][0-9A-Fa-f]+&?|\d+(\.\d+)?([eE][+-]?\d+)?[%&!#@^]?)/.test(line.slice(at))) {
			const match = /^(&[HhOo][0-9A-Fa-f]+&?|\d+(\.\d+)?([eE][+-]?\d+)?[%&!#@^]?)/.exec(line.slice(at))!;
			push('number', at, at + match[0].length);
			at += match[0].length;
		} else if (/[A-Za-z_]/.test(char)) {
			const word = /^[A-Za-z_][A-Za-z0-9_]*/.exec(line.slice(at))![0];
			const lower = word.toLowerCase();
			const rest = line.slice(at + word.length);
			if (word === '_' && /^\s*$/.test(rest)) push('continuation', at, at + 1);
			else push(KEYWORDS.has(lower) ? 'keyword' : TYPES.has(lower) ? 'type' : 'identifier', at, at + word.length);
			at += word.length;
		} else if (/[+\-*/\\^&=<>]/.test(char)) {
			push('operator', at, at + 1);
			at++;
		} else if (/[(),.:;!]/.test(char)) {
			push('punctuation', at, at + 1);
			at++;
		} else {
			push('invalid', at, at + 1);
			at++;
		}
	}
}

/** The procedures of `source` (Sub, Function and Property lines), 1-based. */
export function demoProcedures(source: string): VbaProcedureEntry[] {
	const found: VbaProcedureEntry[] = [];
	source.split(/\r?\n/).forEach((line, index) => {
		const match = /^\s*(?:(?:Public|Private|Friend)\s+)?(?:Static\s+)?(Sub|Function|Property\s+(?:Get|Let|Set))\s+([A-Za-z_]\w*)/i.exec(line);
		if (!match) return;
		const name = match[2]!;
		// An event handler (`Workbook_Open`) belongs to its object in the Object box.
		const object = /^(Workbook|Worksheet|UserForm|Class)_/.exec(name)?.[1];
		found.push({ name, line: index + 1, kind: match[1]!, ...(object ? { object } : {}) });
	});
	return found;
}

const BLOCK = [
	'Public Sub Procedure{n}()',
	"    ' Procedure {n} adds the numbers to {n}",
	'    Dim total As Long, i As Long',
	'    For i = 1 To {n}',
	'        total = total + i',
	'    Next i',
	'    If total > &H10 Then Debug.Print "Total of {n}: " & total',
	'    MsgBox "Done", vbOKOnly + vbInformation, "Procedure {n}"',
	'End Sub',
	'',
];

/** A module of exactly `lines` lines made of small procedures, with a header. */
export function generateModule(lines: number, crlf = false): string {
	const out = ['Attribute VB_Name = "Big"', 'Option Explicit', ''];
	let n = 1;
	while (out.length < lines) {
		for (const line of BLOCK) if (out.length < lines) out.push(line.replaceAll('{n}', String(n)));
		n++;
	}
	return out.slice(0, lines).join(crlf ? '\r\n' : '\n');
}

export const MODULE1 = [
	'Attribute VB_Name = "Module1"',
	'Option Explicit',
	'',
	'Public Sub Hello()',
	'    MsgBox "Hello, world", vbOKOnly + vbInformation',
	'End Sub',
	'',
	'Public Sub CountTo(ByVal n As Long)',
	'    Dim i As Long',
	'    For i = 1 To n',
	'        Debug.Print i',
	'    Next i',
	'End Sub',
	'',
	'Sub Broken()',
	'    x = = 1',
	'End Sub',
].join('\r\n');

const THIS_WORKBOOK = [
	'Option Explicit',
	'',
	'Private Sub Workbook_Open()',
	'    Debug.Print "Opened"',
	'End Sub',
	'',
	'Private Sub Workbook_BeforeClose(Cancel As Boolean)',
	'End Sub',
].join('\r\n');

export const DIAGNOSTICS: VbaDiagnosticEntry[] = [
	{ message: 'Compile error: Expected: expression', line: 16, column: 9, severity: 'error' },
	{ message: 'Variable not defined: x', line: 16, column: 5, severity: 'warning' },
];

export function demoProject(overrides: Partial<VbaEditorProject> = {}): VbaEditorProject {
	return {
		name: 'VBAProject',
		document: 'Book1.xlsm',
		groups: [
			{ kind: 'document', label: 'Microsoft Excel Objects' },
			{ kind: 'form', label: 'Forms' },
			{ kind: 'standard', label: 'Modules' },
			{ kind: 'class', label: 'Class Modules' },
		],
		modules: [
			{
				id: 'ThisWorkbook',
				name: 'ThisWorkbook',
				kind: 'document',
				source: THIS_WORKBOOK,
				procedures: demoProcedures(THIS_WORKBOOK),
			},
			{ id: 'Sheet1', name: 'Sheet1', kind: 'document', source: '' },
			{
				id: 'Module1',
				name: 'Module1',
				kind: 'standard',
				source: MODULE1,
				procedures: demoProcedures(MODULE1),
				diagnostics: DIAGNOSTICS,
			},
			{ id: 'Counter', name: 'Counter', kind: 'class', source: 'Private mCount As Long\r\n' },
		],
		...overrides,
	};
}

export function demoMacros(overrides: Partial<VbaMacrosModel> = {}): VbaMacrosModel {
	return {
		macros: [
			{ name: 'Hello', qualifiedName: 'Module1.Hello', module: 'Module1', description: 'Says hello.', shortcut: 'h' },
			{ name: 'Report', qualifiedName: 'Module1.Report', module: 'Module1' },
			{ name: 'ResetTotals', qualifiedName: 'Module2.ResetTotals', module: 'Module2', description: 'Clears the totals.' },
		],
		scopes: [
			{ id: 'all', label: 'All Open Workbooks' },
			{ id: 'this', label: 'This Workbook' },
		],
		canRun: true,
		canEdit: true,
		...overrides,
	};
}
