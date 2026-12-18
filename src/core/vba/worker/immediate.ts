/**
 * The Immediate window's code as a module of its own: the statements become the body of one
 * procedure (`?expr` is `Debug.Print expr`), compiled with the project. The code must stay inside
 * that procedure: code that ends it or declares another is refused.
 */
import { listProcedures } from 'vba-interpreter/lang';
import type { VbaRunModule } from '../run/protocol';

const PROCEDURE = 'ImmediateRun';

/** `?expr` written as the `Debug.Print expr` it stands for. */
export const immediateLines = (code: string): string[] =>
	code
		.split(/\r\n|\r|\n/)
		.map((line) => (/^\s*\?/.test(line) ? line.replace(/^(\s*)\?/, '$1Debug.Print ') : line));

/** The module that runs `code`, or why it cannot. */
export function immediateModule(
	code: string,
	modules: readonly VbaRunModule[],
): { module: VbaRunModule; procedure: string } | { error: string } {
	const taken = new Set(modules.map((module) => module.name.toLowerCase()));
	let name = 'ImmediateWindow';
	for (let n = 2; taken.has(name.toLowerCase()); n++) name = `ImmediateWindow${n}`;
	const lines = immediateLines(code);
	const source = `Public Sub ${PROCEDURE}()\r\n${lines.join('\r\n')}\r\nEnd Sub\r\n`;
	let procedures;
	try {
		procedures = listProcedures(source, { moduleKind: 'standard', moduleName: name });
	} catch {
		return { error: 'The Immediate code is too long or too complex.' };
	}
	const only = procedures[0];
	if (procedures.length !== 1 || only?.name !== PROCEDURE || only.span.end.line < lines.length + 2)
		return { error: 'The Immediate window runs statements, not declarations.' };
	return { module: { name, kind: 'standard', source }, procedure: PROCEDURE };
}
