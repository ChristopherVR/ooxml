// Canonical modern DOCX implementation; legacy CFB codecs live in ole2.
// Document variables (`w:docVars` in settings.xml, ECMA-376 Part 1, 17.15.1.31) and the
// DOCVARIABLE field that shows one (17.16.5.17).
import { applyFieldFormat, parseFieldInstruction } from './field-format';
import { children, first, getW, type XmlElement } from './xml';

/** The document variables of a settings root, by name in document order; undefined for none. */
export function readDocumentVariables(
	settings: XmlElement,
): Readonly<Record<string, string>> | undefined {
	const list = first(settings, 'docVars');
	if (!list) return undefined;
	const variables: Record<string, string> = {};
	for (const variable of children(list, 'docVar')) {
		const name = getW(variable, 'name');
		const value = getW(variable, 'val');
		if (name && value !== undefined && !Object.hasOwn(variables, name)) variables[name] = value;
	}
	return Object.keys(variables).length ? variables : undefined;
}

/**
 * A DOCVARIABLE result: the named variable's value with the field's `\*` formats, a name matched
 * exactly first and then without regard to case. Undefined when the field names no variable or one the
 * document does not hold, or uses a switch this package does not evaluate: such a field keeps
 * the result it was saved with.
 */
export function docVariableResult(
	instr: string,
	variables: Readonly<Record<string, string>> | undefined,
): string | undefined {
	const field = parseFieldInstruction(instr);
	const name = field?.name === 'DOCVARIABLE' ? field.args[0] : undefined;
	if (!field || !name || !variables) return undefined;
	const value = Object.hasOwn(variables, name)
		? variables[name]
		: Object.entries(variables).find(([key]) => key.toLowerCase() === name.toLowerCase())?.[1];
	return value === undefined ? undefined : applyFieldFormat(value, field.format);
}
