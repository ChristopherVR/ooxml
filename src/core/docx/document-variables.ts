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
 * A DOCVARIABLE result: the named variable's value with the field's formats, a name matched
 * exactly first and then without regard to case. Only an explicit update replaces the saved
 * result of a missing or nameless variable with Word's bold error. Unknown switches are left alone.
 */
export function docVariableResult(
	instr: string,
	variables: Readonly<Record<string, string>> | undefined,
	errors = false,
): { text: string; bold?: true } | undefined {
	const field = parseFieldInstruction(instr);
	if (field?.name !== 'DOCVARIABLE') return undefined;
	const name = field.args[0];
	if (!name)
		return errors ? { text: 'Error! Document Variable not defined.', bold: true } : undefined;
	const value = !variables
		? undefined
		: Object.hasOwn(variables, name)
			? variables[name]
			: Object.entries(variables).find(([key]) => key.toLowerCase() === name.toLowerCase())?.[1];
	if (value === undefined)
		return errors ? { text: 'Error! No document variable supplied.', bold: true } : undefined;
	return { text: applyFieldFormat(value, field.format) };
}
