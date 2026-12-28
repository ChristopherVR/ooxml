import type { VisioFormulaAst, VisioFormulaValue } from './formula';

// Changes to the text and the tree of a formula that takes a new value (`edit-formula-writer.ts`,
// `edit-instance-formula.ts`): the arguments of BOUND, SETATREF and SETATREFEXPR.

type Call = Extract<VisioFormulaAst, { kind: 'call' }>;

/** A number as a formula writes it, in the unit it is stored in. */
export const literal = (value: VisioFormulaValue): string =>
	`${String(value.value).toUpperCase()}${{ length: 'IN', angle: 'RAD' }[value.unit as string] ?? ''}`;

/**
 * `source` with the first argument of each call of `name` replaced, or with `once` of the first
 * call only. Text in quotes is skipped; linear in the source.
 */
export function replaceFirstArgument(
	source: string,
	name: string,
	value: string,
	once = false,
): string {
	let result = '';
	let copied = 0;
	const token = new RegExp(`"[^"]*"|\\b${name}\\s*\\(`, 'gi');
	for (let call = token.exec(source); call; call = token.exec(source)) {
		if (call[0].startsWith('"')) continue;
		const start = token.lastIndex;
		let depth = 0,
			quoted = false,
			end = start;
		for (; end < source.length; end++) {
			const char = source[end]!;
			if (char === '"') quoted = !quoted;
			else if (quoted) continue;
			else if (char === '(') depth++;
			else if (!depth && (char === ',' || char === ')')) break;
			else if (char === ')') depth--;
		}
		result += source.slice(copied, start) + value;
		copied = end;
		if (once) break;
		token.lastIndex = end;
	}
	return result + source.slice(copied);
}

/** `ast` with each call that `replace` answers for replaced. */
export function withCalls(
	ast: VisioFormulaAst,
	replace: (call: Call) => VisioFormulaAst | undefined,
): VisioFormulaAst {
	if (ast.kind === 'unary') return { ...ast, operand: withCalls(ast.operand, replace) };
	if (ast.kind === 'binary')
		return { ...ast, left: withCalls(ast.left, replace), right: withCalls(ast.right, replace) };
	if (ast.kind !== 'call') return ast;
	return replace(ast) ?? { ...ast, args: ast.args.map((arg) => withCalls(arg, replace)) };
}

/** `ast` with each SETATREFEXPR standing for the new value. */
export const withNewValue = (ast: VisioFormulaAst, value: VisioFormulaValue): VisioFormulaAst =>
	withCalls(ast, (call) =>
		call.name === 'SETATREFEXPR' ? { kind: 'number', ...value } : undefined,
	);

/** The SETATREF calls of a formula: each one redirects the value. */
export function redirectCalls(ast: VisioFormulaAst): Call[] {
	const found: Call[] = [];
	withCalls(ast, (call) => {
		if (call.name !== 'SETATREF') return undefined;
		found.push(call);
		return call;
	});
	return found;
}

/**
 * The set expression of the one SETATREF call in `source` as Visio writes it into the target cell:
 * its text with `value` in the place of each SETATREFEXPR call.
 */
export function setExpression(source: string, value: string): string | undefined {
	const call = /\bSETATREF\s*\(/i.exec(source);
	if (!call || source.includes('"')) return;
	const start = call.index + call[0].length;
	let depth = 0,
		comma = -1,
		end = start;
	for (; end < source.length; end++) {
		const char = source[end]!;
		if (char === '(') depth++;
		else if (char === ')' && !depth--) break;
		else if (char === ',' && !depth && comma < 0) comma = end;
	}
	if (comma < 0 || end >= source.length) return;
	return source
		.slice(comma + 1, end)
		.trim()
		.replace(/\bSETATREFEXPR\s*\([^()]*\)/gi, value);
}
